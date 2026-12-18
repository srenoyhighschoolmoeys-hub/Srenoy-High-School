import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  FileSpreadsheet,
  Search,
  Download,
  Loader2,
  AlertCircle,
  CheckCircle2,
  ArrowRight,
  Table2,
  Users,
  BookOpen,
  RefreshCw,
  Award,
  Link2,
  Layers,
  ExternalLink,
  Target,
  Columns3,
} from 'lucide-react';
import {
  BookEntryRow,
  GovernanceBookConfig,
  SchoolProfile,
  Source1ColumnDef,
  Source1MasterSummary,
  SpreadsheetSummary,
  StudentRecord,
} from '../types/governance';
import {
  DiagnosedSheetsError,
  diagnoseSheetsError,
  extractSpreadsheetId,
  getSpreadsheetMetadata,
  readSheetRange,
} from '../services/googleSheets';
import {
  AppendixExportColumn,
  exportOfficialAppendixPdf,
  exportTableToAppendixExcel,
} from '../services/appendixExportImport';
import {
  JoinedStudentScoreRecord,
  buildStudentPlanDrafts,
  detect4DigitIdColumnIndex,
  extractSubjectScoresFromRow,
  inferSubjectColumnsFromSheet,
  joinAllThreeSourcesBy4DigitId,
  normalize4DigitStudentId,
  parseNumericScore,
  pctToMoeysGrade,
  pickBestScoreTab,
  pickBestStudentTab,
} from '../services/studentPlanGenerator';
import {
  DEFAULT_SOURCE3_SHEET_ID,
  HomeroomTeacherInfo,
  detectGradeAndRoomColumns,
  detectSplitNameColumns,
  formatGradeRoomClass,
  loadDualSourceConfig as loadDualConfig,
  parseHomeroomTeachersFromRawRows,
  parseSource1RawToMasterStudents,
  pickCandidateHomeroomTabs,
  saveDualSourceConfig as saveDualConfig,
} from '../services/source1MasterStudents';
import {
  ParsedSource3Tab,
  mergeSource3TabsIntoLookup,
  parseSource3TabSmart,
} from '../services/source3Grade7Parser';
import { ExcelPdfToolbar } from './ExcelPdfToolbar';
import { StudentPlanBuilder } from './StudentPlanBuilder';

export type ImporterTabMode =
  | 'student-plans'
  | 'tri-join'
  | 'students-source'
  | 'scores-source'
  | 'book-source';

interface SheetDataImporterViewProps {
  accessToken: string;
  userEmail: string;
  currentSpreadsheet: SpreadsheetSummary;
  schoolProfile?: SchoolProfile;
  books: GovernanceBookConfig[];
  isManager: boolean;
  existingStudents: StudentRecord[];
  existingP2Rows?: BookEntryRow[];
  initialTab?: ImporterTabMode;
  hideSourceOverview?: boolean;
  onNavigateToSheetImport?: () => void;
  hasStudentsTab: boolean;
  availableTabs: Array<{ title: string }>;
  onSource1MasterSynced?: (students: StudentRecord[], summary: Source1MasterSummary) => void;
  onMirrorColumnsToSystemSheet?: (
    columns: Source1ColumnDef[],
    students: Array<Omit<StudentRecord, 'rowNumber'>>
  ) => void;
  onImportStudents: (students: Array<Omit<StudentRecord, 'rowNumber'>>) => void;
  onImportBookEntries: (
    book: GovernanceBookConfig,
    rows: Array<Record<string, string>>
  ) => void;
  onInitializeMissingTabs: () => void;
  onReauthorizeSheets: () => Promise<string | null>;
  onApiError: (err: unknown, fallbackMsg: string) => void;
}

function colLettersToIndex(letters: string): number {
  let num = 0;
  const upper = letters.toUpperCase();
  for (let i = 0; i < upper.length; i++) {
    num = num * 26 + (upper.charCodeAt(i) - 64);
  }
  return Math.max(0, num - 1);
}

function indexToColLetters(index: number): string {
  let n = index + 1;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

function parseRangeOrigin(rangeStr: string): { startColIndex: number; startRowNum: number } {
  const cleaned = rangeStr.includes('!') ? rangeStr.split('!').slice(1).join('!') : rangeStr;
  const match = cleaned.trim().match(/^([A-Za-z]+)(\d*)/);
  if (!match) return { startColIndex: 0, startRowNum: 1 };
  return {
    startColIndex: colLettersToIndex(match[1]),
    startRowNum: match[2] ? Math.max(1, Number(match[2])) : 1,
  };
}

function buildColumnsAndRows(
  rawRows: string[][],
  firstRowIsHeader: boolean,
  rangeStr: string
) {
  const origin = parseRangeOrigin(rangeStr || 'A1');
  if (rawRows.length === 0) {
    return { origin, columns: [], dataRows: [] };
  }
  const maxCols = rawRows.reduce((max, r) => Math.max(max, r.length), 1);
  const headerRow = firstRowIsHeader ? rawRows[0] || [] : [];
  const columns = Array.from({ length: maxCols }, (_, idx) => {
    const colLetter = indexToColLetters(origin.startColIndex + idx);
    const text = (headerRow[idx] || '').trim();
    return {
      index: idx,
      colLetter,
      label: text || `ជួរឈរ ${colLetter}`,
    };
  });
  const slice = firstRowIsHeader ? rawRows.slice(1) : rawRows;
  const dataRows = slice
    .map((cells, i) => ({
      sheetRowNum: origin.startRowNum + (firstRowIsHeader ? 1 : 0) + i,
      cells,
    }))
    .filter((r) => r.cells.some((c) => (c || '').trim() !== ''));

  return { origin, columns, dataRows };
}

function autoMatchColumnIndex(headers: string[], hints: string[]): string {
  // Priority-ordered hint matching so higher-priority hints (e.g. អត្តលេខ) always beat fallbacks (e.g. ល.រ)
  for (const hint of hints) {
    const lowerHint = hint.toLowerCase();
    for (let i = 0; i < headers.length; i++) {
      const h = (headers[i] || '').trim().toLowerCase();
      if (!h) continue;
      if (h.includes(lowerHint)) {
        return String(i);
      }
    }
  }
  return '';
}

function normalizeKhmerDigits(val: string): string {
  return val.replace(/[០-៩]/g, (d) => String('០១២៣៤៥៦៧៨៩'.indexOf(d)));
}

function computeMoeysGrade(
  rawScore: string,
  rawGrade: string,
  maxScore: number
): 'A' | 'B' | 'C' | 'D' | 'E' | 'F' | '' {
  const g = rawGrade.trim().toUpperCase();
  if (g === 'A' || g === 'B' || g === 'C' || g === 'D' || g === 'E' || g === 'F') {
    return g;
  }
  const numStr = normalizeKhmerDigits(rawScore).replace(/[^\d.-]/g, '');
  if (!numStr) return '';
  const n = Number(numStr);
  if (!Number.isFinite(n)) return '';
  const pct = maxScore > 0 ? (n / maxScore) * 100 : n;
  if (pct >= 90) return 'A';
  if (pct >= 80) return 'B';
  if (pct >= 71) return 'C';
  if (pct >= 61) return 'D';
  if (pct >= 51) return 'E';
  return 'F';
}

const STUDENT_FIELDS: Array<{
  key: keyof Omit<StudentRecord, 'rowNumber'>;
  labelKm: string;
  required?: boolean;
  hints: string[];
}> = [
  { key: 'studentId', labelKm: 'អត្តលេខសិស្ស (ID)', hints: ['អត្តលេខ', 'លេខកូដ', 'id', 'code', 'ល.រ'] },
  {
    key: 'fullName',
    labelKm: 'គោត្តនាម-នាមសិស្ស',
    required: true,
    hints: ['គោត្តនាម', 'ឈ្មោះសិស្ស', 'ឈ្មោះ', 'នាមត្រកូល', 'នាមខ្លួន', 'name', 'student'],
  },
  { key: 'gender', labelKm: 'ភេទ (ប្រុស/ស្រី)', hints: ['ភេទ', 'sex', 'gender'] },
  { key: 'dob', labelKm: 'ថ្ងៃខែឆ្នាំកំណើត', hints: ['កំណើត', 'ថ្ងៃខែ', 'dob', 'birth'] },
  { key: 'gradeClass', labelKm: 'ថ្នាក់ / កម្រិត', required: true, hints: ['ថ្នាក់', 'កម្រិត', 'class', 'grade'] },
  {
    key: 'guardianName',
    labelKm: 'ឈ្មោះអាណាព្យាបាល',
    hints: ['អាណាព្យាបាល', 'ឪពុក', 'ម្តាយ', 'guardian', 'parent'],
  },
  { key: 'guardianPhone', labelKm: 'លេខទូរស័ព្ទអាណាព្យាបាល', hints: ['ទូរស័ព្ទ', 'phone', 'tel', 'contact'] },
  { key: 'status', labelKm: 'ស្ថានភាពសិក្សា', hints: ['ស្ថានភាព', 'status'] },
  { key: 'note', labelKm: 'ផ្សេងៗ / សម្គាល់', hints: ['ផ្សេង', 'សម្គាល់', 'note'] },
];

const SCORE_FIELDS: Array<{
  key: 'studentId' | 'studentName' | 'gradeClass' | 'score' | 'gradeLetter' | 'subject';
  labelKm: string;
  required?: boolean;
  hints: string[];
}> = [
  { key: 'studentId', labelKm: 'អត្តលេខសិស្ស (សម្រាប់ផ្គូផ្គង)', hints: ['អត្តលេខ', 'លេខកូដ', 'id', 'code'] },
  {
    key: 'studentName',
    labelKm: 'ឈ្មោះសិស្ស (សម្រាប់ផ្គូផ្គង)',
    required: true,
    hints: ['គោត្តនាម', 'ឈ្មោះសិស្ស', 'ឈ្មោះ', 'name', 'student'],
  },
  {
    key: 'gradeClass',
    labelKm: 'ថ្នាក់ (បើគ្មាន ប្រព័ន្ធទាញពី Sheet សិស្ស)',
    hints: ['ថ្នាក់', 'កម្រិត', 'class', 'grade'],
  },
  {
    key: 'score',
    labelKm: 'ពិន្ទុ / មធ្យមភាគ (លេខ)',
    hints: ['ពិន្ទុ', 'មធ្យមភាគ', 'សរុប', 'score', 'avg', 'total', 'point'],
  },
  { key: 'gradeLetter', labelKm: 'និទ្ទេស A–F (បើមានស្រាប់)', hints: ['និទ្ទេស', 'grade', 'rank', 'ចំណាត់ថ្នាក់'] },
  { key: 'subject', labelKm: 'មុខវិជ្ជា (បើមានក្នុងជួរឈរ)', hints: ['មុខវិជ្ជា', 'subject'] },
];

// =========================================================================
// Reusable 2-Step Sheet Connector + Always-Visible Tab (សន្លឹក) + Range Picker
// =========================================================================

interface SourcePickerPanelProps {
  title: string;
  subtitle: string;
  sheetInput: string;
  onSheetInputChange: (val: string) => void;
  sheetPlaceholder: string;
  quickShortcuts?: Array<{ label: string; onClick: () => void }>;
  meta: SpreadsheetSummary | null;
  selectedTab: string;
  onSelectTab: (tabTitle: string) => void;
  rangeInput: string;
  onRangeInputChange: (val: string) => void;
  rangePlaceholder: string;
  firstRowIsHeader: boolean;
  onFirstRowIsHeaderChange: (checked: boolean) => void;
  resolvedRange: string;
  isLoadingTabs: boolean;
  isLoadingData: boolean;
  error: DiagnosedSheetsError | null;
  onLoadTabs: () => void;
  onReadRange: (overrideTab?: string, overrideRange?: string) => void;
  onReauthorizeSheets: () => Promise<void>;
  readButtonLabel: string;
  rawPreviewColumns: Array<{ index: number; colLetter: string; label: string }>;
  rawPreviewRows: Array<{ sheetRowNum: number; cells: string[] }>;
}

const SourcePickerPanel: React.FC<SourcePickerPanelProps> = ({
  title,
  subtitle,
  sheetInput,
  onSheetInputChange,
  sheetPlaceholder,
  quickShortcuts,
  meta,
  selectedTab,
  onSelectTab,
  rangeInput,
  onRangeInputChange,
  rangePlaceholder,
  firstRowIsHeader,
  onFirstRowIsHeaderChange,
  resolvedRange,
  isLoadingTabs,
  isLoadingData,
  error,
  onLoadTabs,
  onReadRange,
  onReauthorizeSheets,
  readButtonLabel,
  rawPreviewColumns,
  rawPreviewRows,
}) => {
  const [isReauthing, setIsReauthing] = useState(false);
  const inputId = extractSpreadsheetId(sheetInput);
  const metaMatchesInput = Boolean(meta && inputId && meta.spreadsheetId === inputId);

  return (
    <div className="no-print bg-white border border-slate-200 rounded-xl p-6 space-y-5">
      <div>
        <h3 className="text-base font-bold text-slate-900">{title}</h3>
        <p className="text-xs text-slate-600 mt-0.5">{subtitle}</p>
      </div>

      {/* STEP 1: Connect Google Sheet ID / URL -> List ALL Tabs (សន្លឹក) */}
      <form
        onSubmit={(e) => {
          e.preventDefault();
          onLoadTabs();
        }}
        className="space-y-2.5 pb-5 border-b border-slate-200"
      >
        <div className="flex flex-wrap items-center justify-between gap-2">
          <label className="text-xs font-semibold text-slate-800 inline-flex items-center gap-1.5">
            <span className="w-5 h-5 rounded-md bg-blue-900 text-white text-[11px] font-bold inline-flex items-center justify-center">
              ១
            </span>
            <span>បិទភ្ជាប់ Google Sheet ID ឬ URL រួចចុច «បង្ហាញសន្លឹកទាំងអស់»</span>
          </label>
          {quickShortcuts && quickShortcuts.length > 0 && (
            <div className="flex flex-wrap items-center gap-2">
              {quickShortcuts.map((sc, i) => (
                <button
                  key={i}
                  type="button"
                  onClick={sc.onClick}
                  className="text-[11px] font-medium text-blue-900 hover:underline cursor-pointer"
                >
                  {sc.label}
                </button>
              ))}
            </div>
          )}
        </div>

        <div className="flex flex-col sm:flex-row gap-2.5">
          <input
            type="text"
            value={sheetInput}
            onChange={(e) => onSheetInputChange(e.target.value)}
            placeholder={sheetPlaceholder}
            className="flex-1 px-3 py-2 text-sm font-mono border border-slate-300 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
          />
          <button
            type="submit"
            disabled={isLoadingTabs || !sheetInput.trim()}
            className="px-4 py-2 text-sm font-semibold text-blue-950 bg-slate-100 hover:bg-slate-200 border border-slate-300 rounded-lg inline-flex items-center justify-center gap-2 whitespace-nowrap cursor-pointer disabled:opacity-50"
          >
            {isLoadingTabs ? (
              <Loader2 className="w-4 h-4 animate-spin" />
            ) : (
              <FileSpreadsheet className="w-4 h-4" />
            )}
            <span>បង្ហាញសន្លឹកទាំងអស់</span>
          </button>
        </div>

        {metaMatchesInput && meta && (
          <div className="flex flex-wrap items-center justify-between gap-2 pt-1">
            <span className="text-xs font-semibold text-emerald-700 inline-flex items-center gap-1.5">
              <CheckCircle2 className="w-3.5 h-3.5" />
              <span>បានភ្ជាប់ឯកសារ៖ {meta.title}</span>
              <span className="text-slate-500 font-normal">
                (រកឃើញ {meta.tabs.length} សន្លឹក)
              </span>
            </span>
          </div>
        )}

        {!metaMatchesInput && sheetInput.trim() && (
          <p className="text-[11px] text-amber-700">
            អ្នកបានប្តូរ Sheet ID ថ្មី — សូមចុច «បង្ហាញសន្លឹកទាំងអស់» ដើម្បីមើលបញ្ជីសន្លឹក (Tabs) ក្នុងឯកសារនេះ។
          </p>
        )}
      </form>

      {/* STEP 2: ALWAYS VISIBLE Tab (សន្លឹក) Selector + Exact Range Picker */}
      <div className="space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="text-xs font-semibold text-slate-800 inline-flex items-center gap-1.5">
            <span className="w-5 h-5 rounded-md bg-blue-900 text-white text-[11px] font-bold inline-flex items-center justify-center">
              ២
            </span>
            <span>ជ្រើសរើសសន្លឹក (Sheet / Tab) និងកំណត់ Range ជាក់លាក់</span>
          </div>
          {resolvedRange && (
            <span className="text-xs font-mono text-slate-500">
              កំពុងអាន៖ {resolvedRange}
            </span>
          )}
        </div>

        {/* Clickable List of ALL Tabs in the connected Spreadsheet */}
        {metaMatchesInput && meta && meta.tabs.length > 0 && (
          <div className="bg-slate-50 border border-slate-200 rounded-lg p-3 space-y-2">
            <p className="text-[11px] font-semibold text-slate-600 inline-flex items-center gap-1.5">
              <Layers className="w-3.5 h-3.5 text-blue-900" />
              <span>សន្លឹកទាំងអស់ក្នុងឯកសារ «{meta.title}» (ចុចលើសន្លឹកណាមួយដើម្បីជ្រើសរើស)៖</span>
            </p>
            <div className="flex flex-wrap gap-1.5">
              {meta.tabs.map((t) => {
                const isActive = selectedTab === t.title;
                return (
                  <button
                    key={t.sheetId}
                    type="button"
                    onClick={() => {
                      onSelectTab(t.title);
                      onReadRange(t.title, rangeInput);
                    }}
                    className={`px-2.5 py-1.5 text-xs rounded-md border transition-colors cursor-pointer inline-flex items-center gap-1.5 ${
                      isActive
                        ? 'bg-blue-900 text-white border-blue-900 font-semibold'
                        : 'bg-white text-slate-700 border-slate-300 hover:bg-slate-100'
                    }`}
                  >
                    <span>{t.title}</span>
                    <span
                      className={`text-[10px] font-mono ${
                        isActive ? 'text-blue-200' : 'text-slate-400'
                      }`}
                    >
                      {t.rowCount}×{t.columnCount}
                    </span>
                  </button>
                );
              })}
            </div>
          </div>
        )}

        {/* Always-Visible Form Row: Tab Dropdown / Input + Range Input + Read Button */}
        <form
          onSubmit={(e) => {
            e.preventDefault();
            onReadRange();
          }}
          className="grid grid-cols-1 md:grid-cols-12 gap-3 items-end"
        >
          <div className="md:col-span-5">
            <label className="block text-xs font-medium text-slate-700 mb-1">
              សន្លឹក (Sheet / Tab) *
            </label>
            {metaMatchesInput && meta && meta.tabs.length > 0 ? (
              <select
                value={selectedTab}
                onChange={(e) => {
                  onSelectTab(e.target.value);
                  onReadRange(e.target.value, rangeInput);
                }}
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
              >
                {meta.tabs.map((t) => (
                  <option key={t.sheetId} value={t.title}>
                    {t.title} ({t.rowCount} ជួរ × {t.columnCount} ជួរឈរ)
                  </option>
                ))}
              </select>
            ) : (
              <input
                type="text"
                value={selectedTab}
                onChange={(e) => onSelectTab(e.target.value)}
                placeholder="វាយឈ្មោះសន្លឹក ឬចុច «បង្ហាញសន្លឹកទាំងអស់» ខាងលើ..."
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
              />
            )}
          </div>

          <div className="md:col-span-4">
            <label className="block text-xs font-medium text-slate-700 mb-1">
              Range ជាក់លាក់ (ទុកទំនេរ = អានទាំងមូល)
            </label>
            <input
              type="text"
              value={rangeInput}
              onChange={(e) => onRangeInputChange(e.target.value)}
              placeholder={rangePlaceholder}
              className="w-full px-3 py-2 text-sm font-mono border border-slate-300 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
            />
          </div>

          <div className="md:col-span-3">
            <button
              type="submit"
              disabled={isLoadingData || !sheetInput.trim()}
              className="w-full px-4 py-2 text-sm font-semibold text-white bg-blue-900 hover:bg-blue-800 rounded-lg inline-flex items-center justify-center gap-2 whitespace-nowrap cursor-pointer disabled:opacity-50"
            >
              {isLoadingData ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <Search className="w-4 h-4" />
              )}
              <span>{readButtonLabel}</span>
            </button>
          </div>
        </form>

        {/* Quick Range Presets & Header Toggle */}
        <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
          <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
            <span className="text-slate-500">Range រហ័ស៖</span>
            {[
              { label: 'ទាំងមូល (A1:Z2000)', val: 'A1:Z2000' },
              { label: 'A1:J500', val: 'A1:J500' },
              { label: 'A4:M200', val: 'A4:M200' },
              { label: 'A5:H120', val: 'A5:H120' },
            ].map((preset) => (
              <button
                key={preset.val}
                type="button"
                onClick={() => {
                  onRangeInputChange(preset.val);
                  if (metaMatchesInput && selectedTab) {
                    onReadRange(selectedTab, preset.val);
                  }
                }}
                className="px-2 py-0.5 rounded border border-slate-200 bg-slate-50 hover:bg-slate-100 text-slate-700 font-mono cursor-pointer"
              >
                {preset.label}
              </button>
            ))}
          </div>

          <label className="inline-flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer">
            <input
              type="checkbox"
              checked={firstRowIsHeader}
              onChange={(e) => onFirstRowIsHeaderChange(e.target.checked)}
              className="rounded border-slate-300"
            />
            <span>ជួរដំបូងនៃ Range ជាក្បាលតារាង</span>
          </label>
        </div>
      </div>

      {error && (
        <div className="p-4 bg-red-50 border border-red-200 rounded-xl flex items-start gap-2.5 text-xs text-red-900">
          <AlertCircle className="w-4 h-4 text-red-600 shrink-0 mt-0.5" />
          <div className="space-y-1.5 flex-1 min-w-0">
            <p className="font-bold text-red-950">{error.titleKm}</p>
            <p className="leading-relaxed">{error.detailKm}</p>
            {error.rawError && (
              <p className="text-[11px] font-mono text-red-700/90 bg-red-100/70 px-2 py-1 rounded break-all">
                {error.rawError}
              </p>
            )}
            <div className="flex flex-wrap items-center gap-2 pt-1">
              {(error.actionType === 'reauth' || error.actionType === 'share') && (
                <button
                  type="button"
                  disabled={isReauthing}
                  onClick={async () => {
                    setIsReauthing(true);
                    try {
                      await onReauthorizeSheets();
                    } finally {
                      setIsReauthing(false);
                    }
                  }}
                  className="px-3 py-1.5 text-xs font-semibold text-white bg-blue-900 hover:bg-blue-800 rounded-lg inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50"
                >
                  {isReauthing ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <RefreshCw className="w-3.5 h-3.5" />
                  )}
                  <span>ផ្តល់សិទ្ធិ Google Sheets / ប្តូរគណនីម្តងទៀត</span>
                </button>
              )}
              {inputId && (
                <a
                  href={`https://docs.google.com/spreadsheets/d/${inputId}/edit`}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="px-3 py-1.5 text-xs font-medium text-red-900 bg-white border border-red-300 hover:bg-red-50 rounded-lg inline-flex items-center gap-1.5"
                >
                  <ExternalLink className="w-3.5 h-3.5" />
                  <span>បើក Sheet នេះក្នុង Google Sheets</span>
                </a>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Full Exact Raw Range Grid (ALL rows & ALL columns — zero truncation) */}
      {rawPreviewRows.length > 0 && rawPreviewColumns.length > 0 && (
        <div className="space-y-1.5 pt-2 border-t border-slate-100">
          <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
            <span className="font-semibold text-slate-700 inline-flex items-center gap-1.5">
              <Table2 className="w-3.5 h-3.5 text-blue-900" />
              <span>
                ទិន្នន័យដើមទាំងអស់ពីសន្លឹក «{selectedTab}» (
                <strong className="font-mono text-slate-900">{rawPreviewRows.length}</strong> ជួរដេក ·{' '}
                <strong className="font-mono text-blue-700">{rawPreviewColumns.length}</strong> ជួរឈរ)
              </span>
            </span>
            <span className="text-[11px] text-slate-500">
              បើក្បាលតារាងនៅជួរទី ៤ ឬ ៥ សូមប្តូរ Range ឧ. A4:AF200
            </span>
          </div>
          <div className="overflow-auto max-h-[360px] border border-slate-200 rounded-lg">
            <table className="w-full text-[11px] text-left border-collapse">
              <thead className="bg-slate-50 text-slate-700 border-b border-slate-200 sticky top-0 z-10">
                <tr>
                  <th className="px-2 py-1.5 font-mono text-slate-400 border-r border-slate-200 w-10 bg-slate-50">
                    ជួរ
                  </th>
                  {rawPreviewColumns.map((col) => (
                    <th key={col.index} className="px-2.5 py-1.5 font-semibold whitespace-nowrap bg-slate-50">
                      <span className="font-mono text-blue-900 mr-1">[{col.colLetter}]</span>
                      <span>{col.label}</span>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 bg-white">
                {rawPreviewRows.map((r) => (
                  <tr key={r.sheetRowNum} className="hover:bg-blue-50/30">
                    <td className="px-2 py-1 font-mono text-slate-400 border-r border-slate-200 whitespace-nowrap">
                      {r.sheetRowNum}
                    </td>
                    {rawPreviewColumns.map((col) => (
                      <td
                        key={col.index}
                        className="px-2.5 py-1 text-slate-700 whitespace-nowrap max-w-[220px] truncate"
                        title={(r.cells[col.index] || '').trim()}
                      >
                        {(r.cells[col.index] || '').trim() || '—'}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
};

// =========================================================================
// Main Dual-Source Importer Component
// =========================================================================

export const SheetDataImporterView: React.FC<SheetDataImporterViewProps> = ({
  accessToken,
  userEmail,
  currentSpreadsheet,
  schoolProfile,
  books,
  isManager,
  existingStudents,
  existingP2Rows = [],
  initialTab,
  hideSourceOverview = false,
  onNavigateToSheetImport,
  hasStudentsTab,
  availableTabs,
  onSource1MasterSynced,
  onMirrorColumnsToSystemSheet,
  onImportStudents,
  onImportBookEntries,
  onInitializeMissingTabs,
  onReauthorizeSheets,
  onApiError,
}) => {
  const initialSaved = useMemo(() => loadDualConfig(), []);
  const [activeTab, setActiveTab] = useState<ImporterTabMode>(initialTab || 'student-plans');
  const [isAutoSyncing, setIsAutoSyncing] = useState(false);
  const [lastSyncedAt, setLastSyncedAt] = useState<string | null>(null);
  const hasAutoSyncedRef = useRef(false);
  const pendingTabRef = useRef<ImporterTabMode | null>(null);

  useEffect(() => {
    if (pendingTabRef.current) {
      setActiveTab(pendingTabRef.current);
      pendingTabRef.current = null;
      return;
    }
    if (initialTab) {
      setActiveTab(initialTab);
    }
  }, [initialTab]);

  // ==================== SOURCE 1: STUDENT INFO SHEET (AUTHORITATIVE MASTER) ====================
  const initialStuSheetId = initialSaved.studentSheetId || currentSpreadsheet.spreadsheetId;
  const [stuSheetInput, setStuSheetInput] = useState(initialStuSheetId);
  const [stuMeta, setStuMeta] = useState<SpreadsheetSummary | null>(() =>
    initialStuSheetId === currentSpreadsheet.spreadsheetId ? currentSpreadsheet : null
  );
  const [stuTab, setStuTab] = useState(
    initialSaved.studentTab ||
      (initialStuSheetId === currentSpreadsheet.spreadsheetId
        ? pickBestStudentTab(currentSpreadsheet.tabs)
        : '')
  );
  const [stuRange, setStuRange] = useState(() => {
    const r = (initialSaved.studentRange || '').trim();
    if (!r || r.toUpperCase() === 'A1:J500' || r.toUpperCase() === 'A1:Z2000') return '';
    return r;
  });
  const [stuResolvedRange, setStuResolvedRange] = useState('');
  const [stuFirstHeader, setStuFirstHeader] = useState(
    initialSaved.studentFirstRowHeader ?? true
  );
  const [stuRawRows, setStuRawRows] = useState<string[][]>([]);
  const [stuTabsLoading, setStuTabsLoading] = useState(false);
  const [stuLoading, setStuLoading] = useState(false);
  const [stuError, setStuError] = useState<DiagnosedSheetsError | null>(null);
  const [stuColMap, setStuColMap] = useState<Record<string, string>>(
    initialSaved.studentColMap || {}
  );
  const [stuDefaultGrade, setStuDefaultGrade] = useState(initialSaved.studentDefaultGrade || '');
  const [stuSkipDuplicates, setStuSkipDuplicates] = useState(true);
  const [homeroomTab, setHomeroomTab] = useState(initialSaved.homeroomTeacherTab || '');
  const [homeroomTeachersByClass, setHomeroomTeachersByClass] = useState<
    Record<string, HomeroomTeacherInfo>
  >({});
  const [homeroomLoading, setHomeroomLoading] = useState(false);

  // ==================== SOURCE 2: STUDENT SCORES SHEET ====================
  const [scSheetInput, setScSheetInput] = useState(initialSaved.scoreSheetId || '');
  const [scMeta, setScMeta] = useState<SpreadsheetSummary | null>(() =>
    initialSaved.scoreSheetId === currentSpreadsheet.spreadsheetId ? currentSpreadsheet : null
  );
  const [scTab, setScTab] = useState(initialSaved.scoreTab || '');
  const [scRange, setScRange] = useState(() => {
    const r = (initialSaved.scoreRange || '').trim();
    if (!r || r.toUpperCase() === 'A1:M500' || r.toUpperCase() === 'A1:Z2000') return '';
    return r;
  });
  const [scResolvedRange, setScResolvedRange] = useState('');
  const [scFirstHeader, setScFirstHeader] = useState(initialSaved.scoreFirstRowHeader ?? true);
  const [scRawRows, setScRawRows] = useState<string[][]>([]);
  const [scTabsLoading, setScTabsLoading] = useState(false);
  const [scLoading, setScLoading] = useState(false);
  const [scError, setScError] = useState<DiagnosedSheetsError | null>(null);
  const [scColMap, setScColMap] = useState<Record<string, string>>({});
  const [scMaxScore, setScMaxScore] = useState<number>(100);
  const [scTestCycle, setScTestCycle] = useState('តេស្តប្រចាំខែ');
  const [scMonthPeriod, setScMonthPeriod] = useState('ខែទី១');
  const [scSubjectDefault, setScSubjectDefault] = useState('គ្រប់មុខវិជ្ជា (សរុប)');
  const [scDefaultClass, setScDefaultClass] = useState('');
  const [scSearch, setScSearch] = useState('');
  const [scTableViewMode, setScTableViewMode] = useState<'full' | 'compact'>('full');

  // ==================== SOURCE 3: EXTERNAL SHEET / GOVERNANCE BOOK IMPORTER ====================
  const allowedBooks = useMemo(
    () => books.filter((b) => isManager || b.role === 'teacher'),
    [books, isManager]
  );
  const initialBkSheetId = initialSaved.source3SheetId || DEFAULT_SOURCE3_SHEET_ID;
  const [bkSheetInput, setBkSheetInput] = useState(initialBkSheetId);
  const [bkMeta, setBkMeta] = useState<SpreadsheetSummary | null>(() =>
    initialBkSheetId === currentSpreadsheet.spreadsheetId ? currentSpreadsheet : null
  );
  const [bkTab, setBkTab] = useState(
    initialSaved.source3Tab ||
      (initialBkSheetId === currentSpreadsheet.spreadsheetId
        ? currentSpreadsheet.tabs[0]?.title || ''
        : '')
  );
  const [bkRange, setBkRange] = useState(() => {
    const r = (initialSaved.source3Range || '').trim();
    if (!r || r.toUpperCase() === 'A1:Z300' || r.toUpperCase() === 'A1:Z2000') return '';
    return r;
  });
  const [bkResolvedRange, setBkResolvedRange] = useState('');
  const [bkFirstHeader, setBkFirstHeader] = useState(initialSaved.source3FirstRowHeader ?? true);
  const [bkRawRows, setBkRawRows] = useState<string[][]>([]);
  const [s3AllParsedTabs, setS3AllParsedTabs] = useState<ParsedSource3Tab[]>([]);
  const [bkTabsLoading, setBkTabsLoading] = useState(false);
  const [bkLoading, setBkLoading] = useState(false);
  const [bkError, setBkError] = useState<DiagnosedSheetsError | null>(null);
  const [targetBookId, setTargetBookId] = useState(() => allowedBooks[0]?.id || 'teacher-1');
  const [bkColMap, setBkColMap] = useState<Record<string, string>>({});
  const [bkSearch, setBkSearch] = useState('');
  const [bkIdColIdx, setBkIdColIdx] = useState<number>(-1);
  const [triFilter, setTriFilter] = useState<'all' | 'all3' | 'missing-s2' | 'missing-s3' | 'unmatched-s1'>('all');
  const [triSearch, setTriSearch] = useState('');
  const [triViewMode, setTriViewMode] = useState<'summary' | 'all-columns'>('summary');

  const targetBook = useMemo(
    () => allowedBooks.find((b) => b.id === targetBookId) || allowedBooks[0],
    [allowedBooks, targetBookId]
  );

  const p1Book = useMemo(
    () => books.find((b) => b.id === 'principal-1') || null,
    [books]
  );

  const p2Book = useMemo(
    () => books.find((b) => b.id === 'principal-2') || null,
    [books]
  );

  // Automatic Parallel Fetch of Source 1 (Student Info), Source 2 (Student Scores), and Source 3
  const autoSyncBothSources = useCallback(
    async (overrideScoreSheetInput?: string, tokenOverride?: string) => {
      const tok = tokenOverride || accessToken;
      if (!tok) return;
      setIsAutoSyncing(true);
      setStuError(null);
      setScError(null);
      setBkError(null);

      const saved = loadDualConfig();
      const s1Id = extractSpreadsheetId(
        stuSheetInput.trim() || saved.studentSheetId || currentSpreadsheet.spreadsheetId
      );
      const rawS2Input =
        overrideScoreSheetInput !== undefined
          ? overrideScoreSheetInput
          : scSheetInput.trim() || saved.scoreSheetId || '';
      const s2Id = extractSpreadsheetId(rawS2Input);

      const fetchSource1 = async () => {
        if (!s1Id) return;
        setStuLoading(true);
        try {
          let meta =
            stuMeta && stuMeta.spreadsheetId === s1Id
              ? stuMeta
              : s1Id === currentSpreadsheet.spreadsheetId
              ? currentSpreadsheet
              : await getSpreadsheetMetadata(tok, s1Id);
          setStuMeta(meta);
          const tabToUse = pickBestStudentTab(meta.tabs, stuTab || saved.studentTab);
          if (!tabToUse) return;
          setStuTab(tabToUse);
          const rawRng = (stuRange || saved.studentRange || '').trim();
          const rangeToUse =
            !rawRng || rawRng.toUpperCase() === 'A1:J500' || rawRng.toUpperCase() === 'A1:Z2000'
              ? ''
              : rawRng;
          const res = await readSheetRange(tok, s1Id, tabToUse, rangeToUse || undefined);
          setStuResolvedRange(res.resolvedRange);
          setStuRawRows(res.values);
          if (saved.studentSheetId || s1Id !== currentSpreadsheet.spreadsheetId) {
            saveDualConfig({
              studentSheetId: s1Id,
              studentTab: tabToUse,
              studentRange: rangeToUse,
              studentFirstRowHeader: stuFirstHeader,
            });
          }

          // Automatically scan another tab in Source 1 for Homeroom Teachers (គ្រូបន្ទុកថ្នាក់)
          const preferredHrTab = (homeroomTab || saved.homeroomTeacherTab || '').trim();
          const candidateHrTabs = pickCandidateHomeroomTabs(meta.tabs, tabToUse, preferredHrTab);
          if (candidateHrTabs.length > 0) {
            setHomeroomLoading(true);
            try {
              let bestMap: Record<string, HomeroomTeacherInfo> = {};
              let chosenTab = preferredHrTab || candidateHrTabs[0];
              for (const candTab of candidateHrTabs) {
                try {
                  const hrRes = await readSheetRange(tok, s1Id, candTab);
                  const parsedMap = parseHomeroomTeachersFromRawRows(hrRes.values);
                  if (Object.keys(parsedMap).length > Object.keys(bestMap).length) {
                    bestMap = parsedMap;
                    chosenTab = candTab;
                  }
                  if (preferredHrTab && candTab === preferredHrTab) {
                    bestMap = parsedMap;
                    chosenTab = candTab;
                    break;
                  }
                  if (Object.keys(bestMap).length >= 3) break;
                } catch {
                  // try next candidate tab
                }
              }
              setHomeroomTeachersByClass(bestMap);
              if (chosenTab) {
                setHomeroomTab(chosenTab);
                if (Object.keys(bestMap).length > 0) {
                  saveDualConfig({ homeroomTeacherTab: chosenTab });
                }
              }
            } finally {
              setHomeroomLoading(false);
            }
          }
        } catch (err) {
          setStuError(diagnoseSheetsError(err, userEmail, s1Id));
        } finally {
          setStuLoading(false);
        }
      };

      const fetchSource2 = async () => {
        // If Source 2 has an ID configured, fetch it; otherwise auto-detect if currentSpreadsheet has a score tab
        let targetId = s2Id;
        let preferredTab = scTab || saved.scoreTab;
        if (!targetId) {
          const scoreHints = ['score', 'grade', 'result', 'exam', 'ពិន្ទុ', 'និទ្ទេស', 'លទ្ធផល'];
          const autoTab = currentSpreadsheet.tabs.find((t) =>
            scoreHints.some((h) => t.title.toLowerCase().includes(h.toLowerCase()))
          );
          if (!autoTab) return;
          targetId = currentSpreadsheet.spreadsheetId;
          preferredTab = autoTab.title;
          setScSheetInput(targetId);
        }
        setScLoading(true);
        try {
          let meta =
            scMeta && scMeta.spreadsheetId === targetId
              ? scMeta
              : targetId === currentSpreadsheet.spreadsheetId
              ? currentSpreadsheet
              : await getSpreadsheetMetadata(tok, targetId);
          setScMeta(meta);
          const tabToUse = pickBestScoreTab(
            meta.tabs,
            preferredTab,
            targetId === s1Id ? stuTab || saved.studentTab : undefined
          );
          if (!tabToUse) return;
          setScTab(tabToUse);
          const rawScRng = (scRange || saved.scoreRange || '').trim();
          const rangeToUse =
            !rawScRng || rawScRng.toUpperCase() === 'A1:M500' || rawScRng.toUpperCase() === 'A1:Z2000'
              ? ''
              : rawScRng;
          const res = await readSheetRange(tok, targetId, tabToUse, rangeToUse || undefined);
          setScResolvedRange(res.resolvedRange);
          setScRawRows(res.values);
          saveDualConfig({
            scoreSheetId: targetId,
            scoreTab: tabToUse,
            scoreRange: rangeToUse,
            scoreFirstRowHeader: scFirstHeader,
          });
        } catch (err) {
          setScError(diagnoseSheetsError(err, userEmail, targetId));
        } finally {
          setScLoading(false);
        }
      };

      const fetchSource3 = async () => {
        const s3Id = extractSpreadsheetId(
          bkSheetInput.trim() || saved.source3SheetId || DEFAULT_SOURCE3_SHEET_ID
        );
        if (!s3Id) return;
        setBkLoading(true);
        try {
          const meta =
            bkMeta && bkMeta.spreadsheetId === s3Id
              ? bkMeta
              : s3Id === currentSpreadsheet.spreadsheetId
              ? currentSpreadsheet
              : await getSpreadsheetMetadata(tok, s3Id);
          setBkMeta(meta);
          const candidateTab = (bkTab || saved.source3Tab || '').trim();
          const tabToUse =
            candidateTab && meta.tabs.some((t) => t.title === candidateTab)
              ? candidateTab
              : meta.tabs[0]?.title || '';
          if (!tabToUse) return;
          setBkTab(tabToUse);
          const rawBkRng = (bkRange || saved.source3Range || '').trim();
          const rangeToUse =
            !rawBkRng || rawBkRng.toUpperCase() === 'A1:Z300' || rawBkRng.toUpperCase() === 'A1:Z2000'
              ? ''
              : rawBkRng;
          const res = await readSheetRange(tok, s3Id, tabToUse, rangeToUse || undefined);
          setBkResolvedRange(res.resolvedRange);
          setBkRawRows(res.values);
          saveDualConfig({
            source3SheetId: s3Id,
            source3Tab: tabToUse,
            source3Range: rangeToUse,
            source3FirstRowHeader: bkFirstHeader,
          });

          // Read ALL tabs in Source 3 (up to 8 tabs) so separate Khmer & Math tabs or multi-class tabs all join by អត្តលេខ
          const primaryParsed = parseSource3TabSmart(res.values, tabToUse);
          const otherS3Tabs = meta.tabs
            .map((t) => t.title)
            .filter((t) => t && t !== tabToUse)
            .slice(0, 7);
          if (otherS3Tabs.length > 0) {
            const extraResults = await Promise.all(
              otherS3Tabs.map(async (extraTabTitle) => {
                try {
                  const extraRes = await readSheetRange(tok, s3Id, extraTabTitle);
                  return parseSource3TabSmart(extraRes.values, extraTabTitle);
                } catch {
                  return null;
                }
              })
            );
            setS3AllParsedTabs([
              primaryParsed,
              ...extraResults.filter((x): x is ParsedSource3Tab => x !== null),
            ]);
          } else {
            setS3AllParsedTabs([primaryParsed]);
          }
        } catch (err) {
          setBkError(diagnoseSheetsError(err, userEmail, s3Id));
        } finally {
          setBkLoading(false);
        }
      };

      await Promise.all([fetchSource1(), fetchSource2(), fetchSource3()]);
      setLastSyncedAt(
        new Date().toLocaleTimeString('km-KH', {
          hour: '2-digit',
          minute: '2-digit',
          second: '2-digit',
        })
      );
      setIsAutoSyncing(false);
    },
    [
      accessToken,
      bkFirstHeader,
      bkMeta,
      bkRange,
      bkSheetInput,
      bkTab,
      currentSpreadsheet,
      scFirstHeader,
      scMeta,
      scRange,
      scSheetInput,
      scTab,
      stuFirstHeader,
      stuMeta,
      stuRange,
      stuSheetInput,
      stuTab,
      homeroomTab,
      userEmail,
    ]
  );

  // Manual 1-click selection of the Homeroom Teacher tab inside Source 1
  const handleSelectHomeroomTab = useCallback(
    async (nextTab: string) => {
      setHomeroomTab(nextTab);
      saveDualConfig({ homeroomTeacherTab: nextTab });
      if (!nextTab) {
        setHomeroomTeachersByClass({});
        return;
      }
      const s1Id = extractSpreadsheetId(stuSheetInput.trim()) || currentSpreadsheet.spreadsheetId;
      if (!s1Id) return;
      let tok = accessToken;
      if (!tok) {
        const refreshed = await onReauthorizeSheets();
        if (!refreshed) return;
        tok = refreshed;
      }
      setHomeroomLoading(true);
      try {
        const hrRes = await readSheetRange(tok, s1Id, nextTab);
        const parsedMap = parseHomeroomTeachersFromRawRows(hrRes.values);
        setHomeroomTeachersByClass(parsedMap);
      } catch (err) {
        onApiError(err, `មិនអាចអានសន្លឹកគ្រូបន្ទុកថ្នាក់ «${nextTab}» បានទេ។`);
      } finally {
        setHomeroomLoading(false);
      }
    },
    [accessToken, currentSpreadsheet.spreadsheetId, onApiError, onReauthorizeSheets, stuSheetInput]
  );

  // Automatically fetch Source 1 & Source 2 immediately on mount!
  useEffect(() => {
    if (hasAutoSyncedRef.current || !accessToken) return;
    hasAutoSyncedRef.current = true;
    void autoSyncBothSources();
  }, [accessToken, autoSyncBothSources]);

  // Parsed tables for all 3 sources
  const stuParsed = useMemo(
    () => buildColumnsAndRows(stuRawRows, stuFirstHeader, stuResolvedRange || stuRange),
    [stuRawRows, stuFirstHeader, stuResolvedRange, stuRange]
  );
  const scParsed = useMemo(
    () => buildColumnsAndRows(scRawRows, scFirstHeader, scResolvedRange || scRange),
    [scRawRows, scFirstHeader, scResolvedRange, scRange]
  );
  const bkParsed = useMemo(
    () => buildColumnsAndRows(bkRawRows, bkFirstHeader, bkResolvedRange || bkRange),
    [bkRawRows, bkFirstHeader, bkResolvedRange, bkRange]
  );

  // Auto-map Source 1 (Students) — prioritize 4-digit Student ID column
  useEffect(() => {
    if (stuParsed.columns.length === 0) return;
    const labels = stuParsed.columns.map((c) => c.label);
    const next: Record<string, string> = {};
    STUDENT_FIELDS.forEach((f) => {
      next[f.key] = autoMatchColumnIndex(labels, f.hints);
    });
    const detectedIdIdx = detect4DigitIdColumnIndex(stuParsed.columns, stuParsed.dataRows);
    if (detectedIdIdx >= 0) next.studentId = String(detectedIdIdx);
    setStuColMap(next);
  }, [stuParsed.columns, stuParsed.dataRows]);

  // Auto-map Source 2 (Scores) — prioritize 4-digit Student ID column
  useEffect(() => {
    if (scParsed.columns.length === 0) return;
    const labels = scParsed.columns.map((c) => c.label);
    const next: Record<string, string> = {};
    SCORE_FIELDS.forEach((f) => {
      next[f.key] = autoMatchColumnIndex(labels, f.hints);
    });
    const detectedIdIdx = detect4DigitIdColumnIndex(scParsed.columns, scParsed.dataRows);
    if (detectedIdIdx >= 0) next.studentId = String(detectedIdIdx);
    setScColMap(next);
  }, [scParsed.columns, scParsed.dataRows]);

  // Auto-detect Source 3 4-digit Student ID column
  useEffect(() => {
    if (bkParsed.columns.length === 0) {
      setBkIdColIdx(-1);
      return;
    }
    const detected = detect4DigitIdColumnIndex(bkParsed.columns, bkParsed.dataRows);
    setBkIdColIdx(detected);
  }, [bkParsed.columns, bkParsed.dataRows]);

  // Auto-map Source 3 (Governance Book)
  useEffect(() => {
    if (bkParsed.columns.length === 0 || !targetBook) return;
    const labels = bkParsed.columns.map((c) => c.label);
    const next: Record<string, string> = {};
    targetBook.columns.forEach((col) => {
      next[col.key] = autoMatchColumnIndex(labels, [col.labelKm, col.labelEn, col.key]);
    });
    setBkColMap(next);
  }, [bkParsed.columns, targetBook?.id]);

  const makeSimpleError = (titleKm: string, detailKm: string): DiagnosedSheetsError => ({
    titleKm,
    detailKm,
    actionType: 'check_id',
    rawError: '',
  });

  // ==================== STEP 1 & STEP 2 LOADERS ====================

  // Source 1: Load Tabs Only
  const loadStudentTabs = async (overrideSheetId?: string, tokenOverride?: string) => {
    setStuError(null);
    const id = extractSpreadsheetId(overrideSheetId ?? stuSheetInput);
    if (!id) {
      setStuError(
        makeSimpleError(
          'Google Sheet ID ឬ URL មិនត្រឹមត្រូវ',
          'សូមបញ្ចូល Google Sheet ID ឬ URL ពេញលេញសម្រាប់ព័ត៌មានសិស្សឱ្យបានត្រឹមត្រូវ។'
        )
      );
      return;
    }
    setStuTabsLoading(true);
    try {
      const meta = await getSpreadsheetMetadata(tokenOverride || accessToken, id);
      setStuMeta(meta);
      const nextTab = meta.tabs.some((t) => t.title === stuTab)
        ? stuTab
        : meta.tabs[0]?.title || '';
      setStuTab(nextTab);
      setStuRawRows([]);
      setStuResolvedRange('');
      saveDualConfig({ studentSheetId: id, studentTab: nextTab });
    } catch (err) {
      setStuError(diagnoseSheetsError(err, userEmail, id));
      onApiError(err, 'មិនអាចបង្ហាញសន្លឹកពី Sheet ព័ត៌មានសិស្សបានទេ។');
    } finally {
      setStuTabsLoading(false);
    }
  };

  // Source 1: Read Range from chosen Tab
  const loadStudentRange = async (overrideTab?: string, overrideRange?: string, tokenOverride?: string) => {
    setStuError(null);
    const id = extractSpreadsheetId(stuSheetInput);
    if (!id) {
      setStuError(
        makeSimpleError(
          'Google Sheet ID ឬ URL មិនត្រឹមត្រូវ',
          'សូមបញ្ចូល Google Sheet ID ឬ URL ពេញលេញសម្រាប់ព័ត៌មានសិស្សឱ្យបានត្រឹមត្រូវ។'
        )
      );
      return;
    }
    setStuLoading(true);
    const tok = tokenOverride || accessToken;
    try {
      let meta = stuMeta;
      if (!meta || meta.spreadsheetId !== id) {
        meta = await getSpreadsheetMetadata(tok, id);
        setStuMeta(meta);
      }
      const candidateTab = (overrideTab ?? stuTab).trim();
      const tabToUse =
        candidateTab && meta.tabs.some((t) => t.title === candidateTab)
          ? candidateTab
          : meta.tabs[0]?.title || candidateTab;
      const rangeToUse = (overrideRange ?? stuRange).trim();
      setStuTab(tabToUse);
      if (overrideRange !== undefined) setStuRange(overrideRange);
      saveDualConfig({
        studentSheetId: id,
        studentTab: tabToUse,
        studentRange: rangeToUse,
        studentFirstRowHeader: stuFirstHeader,
      });
      if (!tabToUse) {
        setStuError(makeSimpleError('រកមិនឃើញសន្លឹកក្នុងឯកសារនេះទេ', 'សូមពិនិត្យឯកសារ Google Sheet របស់អ្នក។'));
        return;
      }
      const res = await readSheetRange(tok, id, tabToUse, rangeToUse || undefined);
      setStuResolvedRange(res.resolvedRange);
      setStuRawRows(res.values);
      if (res.values.length === 0) {
        setStuError(
          makeSimpleError(
            `សន្លឹក «${tabToUse}» មិនមានទិន្នន័យក្នុង Range នេះទេ`,
            `Range «${rangeToUse || 'A1:Z2000'}» ទំនេរ។ សូមសាកល្បងទុកប្រអប់ Range ទំនេរ ឬជ្រើសរើសសន្លឹកផ្សេង។`
          )
        );
      }
    } catch (err) {
      setStuError(diagnoseSheetsError(err, userEmail, id));
      onApiError(err, 'មិនអាចអាន Sheet ព័ត៌មានសិស្សបានទេ។');
    } finally {
      setStuLoading(false);
    }
  };

  // Source 2: Load Tabs Only
  const loadScoreTabs = async (overrideSheetId?: string, tokenOverride?: string) => {
    setScError(null);
    const id = extractSpreadsheetId(overrideSheetId ?? scSheetInput);
    if (!id) {
      setScError(
        makeSimpleError(
          'Google Sheet ID ឬ URL មិនត្រឹមត្រូវ',
          'សូមបញ្ចូល Google Sheet ID ឬ URL ពេញលេញសម្រាប់ពិន្ទុសិស្សឱ្យបានត្រឹមត្រូវ។'
        )
      );
      return;
    }
    setScTabsLoading(true);
    try {
      const meta = await getSpreadsheetMetadata(tokenOverride || accessToken, id);
      setScMeta(meta);
      const nextTab = meta.tabs.some((t) => t.title === scTab)
        ? scTab
        : meta.tabs[0]?.title || '';
      setScTab(nextTab);
      setScRawRows([]);
      setScResolvedRange('');
      saveDualConfig({ scoreSheetId: id, scoreTab: nextTab });
    } catch (err) {
      setScError(diagnoseSheetsError(err, userEmail, id));
      onApiError(err, 'មិនអាចបង្ហាញសន្លឹកពី Sheet ពិន្ទុសិស្សបានទេ។');
    } finally {
      setScTabsLoading(false);
    }
  };

  // Source 2: Read Range from chosen Tab
  const loadScoreRange = async (overrideTab?: string, overrideRange?: string, tokenOverride?: string) => {
    setScError(null);
    const id = extractSpreadsheetId(scSheetInput);
    if (!id) {
      setScError(
        makeSimpleError(
          'Google Sheet ID ឬ URL មិនត្រឹមត្រូវ',
          'សូមបញ្ចូល Google Sheet ID ឬ URL ពេញលេញសម្រាប់ពិន្ទុសិស្សឱ្យបានត្រឹមត្រូវ។'
        )
      );
      return;
    }
    setScLoading(true);
    const tok = tokenOverride || accessToken;
    try {
      let meta = scMeta;
      if (!meta || meta.spreadsheetId !== id) {
        meta = await getSpreadsheetMetadata(tok, id);
        setScMeta(meta);
      }
      const candidateTab = (overrideTab ?? scTab).trim();
      const tabToUse =
        candidateTab && meta.tabs.some((t) => t.title === candidateTab)
          ? candidateTab
          : meta.tabs[0]?.title || candidateTab;
      const rangeToUse = (overrideRange ?? scRange).trim();
      setScTab(tabToUse);
      if (overrideRange !== undefined) setScRange(overrideRange);
      saveDualConfig({
        scoreSheetId: id,
        scoreTab: tabToUse,
        scoreRange: rangeToUse || 'A1:Z2000',
        scoreFirstRowHeader: scFirstHeader,
      });
      if (!tabToUse) {
        setScError(makeSimpleError('រកមិនឃើញសន្លឹកក្នុងឯកសារនេះទេ', 'សូមពិនិត្យឯកសារ Google Sheet របស់អ្នក។'));
        return;
      }
      const res = await readSheetRange(tok, id, tabToUse, rangeToUse || undefined);
      setScResolvedRange(res.resolvedRange);
      setScRawRows(res.values);
      if (res.values.length === 0) {
        setScError(
          makeSimpleError(
            `សន្លឹក «${tabToUse}» មិនមានទិន្នន័យក្នុង Range នេះទេ`,
            `Range «${rangeToUse || 'A1:Z2000'}» ទំនេរ។`
          )
        );
      }
    } catch (err) {
      setScError(diagnoseSheetsError(err, userEmail, id));
      onApiError(err, 'មិនអាចអាន Sheet ពិន្ទុសិស្សបានទេ។');
    } finally {
      setScLoading(false);
    }
  };

  // Source 3: Load Tabs Only
  const loadBookTabs = async (overrideSheetId?: string, tokenOverride?: string) => {
    setBkError(null);
    const id = extractSpreadsheetId(overrideSheetId ?? bkSheetInput);
    if (!id) {
      setBkError(
        makeSimpleError(
          'Google Sheet ID ឬ URL មិនត្រឹមត្រូវ',
          'សូមបញ្ចូល Google Sheet ID ឬ URL ឱ្យបានត្រឹមត្រូវ។'
        )
      );
      return;
    }
    setBkTabsLoading(true);
    try {
      const meta = await getSpreadsheetMetadata(tokenOverride || accessToken, id);
      setBkMeta(meta);
      const nextTab = meta.tabs.some((t) => t.title === bkTab)
        ? bkTab
        : meta.tabs[0]?.title || '';
      setBkTab(nextTab);
      setBkRawRows([]);
      setS3AllParsedTabs([]);
      setBkResolvedRange('');
      saveDualConfig({ source3SheetId: id, source3Tab: nextTab });
    } catch (err) {
      setBkError(diagnoseSheetsError(err, userEmail, id));
      onApiError(err, 'មិនអាចបង្ហាញសន្លឹកពីប្រភពទី ៣ បានទេ។');
    } finally {
      setBkTabsLoading(false);
    }
  };

  // Source 3: Read Range from chosen Tab
  const loadBookRange = async (
    overrideTab?: string,
    overrideRange?: string,
    tokenOverride?: string,
    overrideSheetId?: string
  ) => {
    setBkError(null);
    const id = extractSpreadsheetId(overrideSheetId ?? bkSheetInput);
    if (!id) {
      setBkError(
        makeSimpleError(
          'Google Sheet ID ឬ URL មិនត្រឹមត្រូវ',
          'សូមបញ្ចូល Google Sheet ID ឬ URL ឱ្យបានត្រឹមត្រូវ។'
        )
      );
      return;
    }
    setBkLoading(true);
    const tok = tokenOverride || accessToken;
    try {
      let meta = bkMeta;
      let sheetChanged = false;
      if (!meta || meta.spreadsheetId !== id) {
        sheetChanged = true;
        meta = await getSpreadsheetMetadata(tok, id);
        setBkMeta(meta);
      }
      const candidateTab = (overrideTab ?? bkTab).trim();
      const tabToUse =
        candidateTab && meta.tabs.some((t) => t.title === candidateTab)
          ? candidateTab
          : meta.tabs[0]?.title || candidateTab;
      const rangeToUse = (overrideRange ?? bkRange).trim();
      setBkTab(tabToUse);
      if (overrideRange !== undefined) setBkRange(overrideRange);
      saveDualConfig({
        source3SheetId: id,
        source3Tab: tabToUse,
        source3Range: rangeToUse,
        source3FirstRowHeader: bkFirstHeader,
      });
      if (!tabToUse) {
        setBkError(makeSimpleError('រកមិនឃើញសន្លឹកក្នុងឯកសារនេះទេ', 'សូមពិនិត្យឯកសារ Google Sheet របស់អ្នក។'));
        return;
      }
      const res = await readSheetRange(tok, id, tabToUse, rangeToUse || undefined);
      setBkResolvedRange(res.resolvedRange);
      setBkRawRows(res.values);
      const parsedTab = parseSource3TabSmart(res.values, tabToUse);
      setS3AllParsedTabs((prev) =>
        sheetChanged
          ? [parsedTab]
          : [parsedTab, ...prev.filter((t) => t.tabTitle !== tabToUse)]
      );
      if (res.values.length === 0) {
        setBkError(
          makeSimpleError(
            `សន្លឹក «${tabToUse}» មិនមានទិន្នន័យក្នុង Range នេះទេ`,
            `Range «${rangeToUse || 'ទាំងអស់'}» ទំនេរ។`
          )
        );
      }
    } catch (err) {
      setBkError(diagnoseSheetsError(err, userEmail, id));
      onApiError(err, 'មិនអាចអានទិន្នន័យប្រភពទី ៣ បានទេ។');
    } finally {
      setBkLoading(false);
    }
  };

  // Authoritative Source 1 Master Student Info (independent of existingStudents to prevent render loops)
  const parsedMasterSource1 = useMemo(
    () =>
      parseSource1RawToMasterStudents({
        rawRows: stuRawRows,
        firstRowIsHeader: stuFirstHeader,
        rangeStr: stuResolvedRange || stuRange,
        tabTitle: stuTab,
        colMapOverride: stuColMap,
        defaultGrade: stuDefaultGrade,
      }),
    [stuRawRows, stuFirstHeader, stuResolvedRange, stuRange, stuTab, stuColMap, stuDefaultGrade]
  );

  const pulledStudentsList = useMemo(() => {
    const existingKeys = new Set(
      existingStudents.map(
        (s) => `${s.fullName.trim().toLowerCase()}|${s.gradeClass.trim().toLowerCase()}`
      )
    );
    const existingIds = new Set(existingStudents.map((s) => s.studentId.trim().toLowerCase()));

    const allWithRows = parsedMasterSource1.students;
    const allParsed: Array<Omit<StudentRecord, 'rowNumber'>> = [];
    const newOnly: Array<Omit<StudentRecord, 'rowNumber'>> = [];

    allWithRows.forEach((rec) => {
      const { rowNumber: _ignored, ...withoutRow } = rec;
      allParsed.push(withoutRow);

      const dupKey = `${rec.fullName.toLowerCase()}|${rec.gradeClass.toLowerCase()}`;
      const isDup =
        existingKeys.has(dupKey) || (rec.studentId && existingIds.has(rec.studentId.toLowerCase()));
      if (!stuSkipDuplicates || !isDup) {
        newOnly.push(withoutRow);
      }
    });

    return {
      columns: parsedMasterSource1.columns,
      allWithRows,
      allParsed,
      newOnly,
    };
  }, [parsedMasterSource1, stuSkipDuplicates, existingStudents]);

  // Immediately promote Source 1 parsed students as the Authoritative System-Wide Master Student Directory
  const lastSyncedSource1SigRef = useRef<string>('');
  useEffect(() => {
    if (!onSource1MasterSynced || parsedMasterSource1.students.length === 0 || !stuMeta) return;
    const sig = [
      stuMeta.spreadsheetId,
      stuTab,
      stuResolvedRange || stuRange,
      parsedMasterSource1.columns.map((c) => c.label).join('|'),
      parsedMasterSource1.students.length,
      parsedMasterSource1.students[0]?.studentId || '',
      parsedMasterSource1.students[0]?.fullName || '',
      lastSyncedAt || '',
    ].join('::');

    if (lastSyncedSource1SigRef.current === sig) return;
    lastSyncedSource1SigRef.current = sig;

    onSource1MasterSynced(parsedMasterSource1.students, {
      active: true,
      spreadsheetId: stuMeta.spreadsheetId,
      spreadsheetTitle: stuMeta.title,
      spreadsheetUrl: stuMeta.spreadsheetUrl,
      tabTitle: stuTab,
      range: stuResolvedRange || stuRange || 'A1:Z2000',
      columns: parsedMasterSource1.columns,
      syncedAt:
        lastSyncedAt ||
        new Date().toLocaleTimeString('km-KH', {
          hour: '2-digit',
          minute: '2-digit',
          second: '2-digit',
        }),
    });
  }, [
    onSource1MasterSynced,
    parsedMasterSource1,
    stuMeta,
    stuTab,
    stuResolvedRange,
    stuRange,
    lastSyncedAt,
  ]);

  // Lookup index combining Source 1 freshly pulled students + existing Students tab (indexed primarily by 4-digit ID!)
  const studentJoinLookup = useMemo(() => {
    type StudentProfileHit = {
      studentId: string;
      studentId4: string;
      fullName: string;
      gender: string;
      dob: string;
      gradeClass: string;
      guardianName: string;
      guardianPhone: string;
    };
    const byId4 = new Map<string, StudentProfileHit>();
    const byId = new Map<string, StudentProfileHit>();
    const byName = new Map<string, StudentProfileHit>();

    const register = (s: {
      studentId: string;
      fullName: string;
      gender: string;
      dob: string;
      gradeClass: string;
      guardianName: string;
      guardianPhone: string;
    }) => {
      const id4 = normalize4DigitStudentId(s.studentId);
      const hit: StudentProfileHit = { ...s, studentId4: id4 };
      if (id4) byId4.set(id4, hit);
      if (s.studentId) byId.set(s.studentId.trim().toLowerCase(), hit);
      if (s.fullName) byName.set(s.fullName.trim().toLowerCase(), hit);
    };

    existingStudents.forEach(register);
    pulledStudentsList.allParsed.forEach(register);
    return { byId4, byId, byName };
  }, [existingStudents, pulledStudentsList.allParsed]);

  // Joined Student Scores + Auto ABC/DEF Grade Analysis + Weak Subject Detection (Source 2 joined with Source 1 by 4-digit ID)
  const joinedScoresAnalysis = useMemo(() => {
    const getCell = (cells: string[], key: string) => {
      const idx = scColMap[key];
      if (idx === '' || idx === undefined) return '';
      return (cells[Number(idx)] || '').trim();
    };

    const mappedIndices = new Set<number>(
      Object.values(scColMap)
        .filter((v) => v !== '' && v !== undefined)
        .map((v) => Number(v))
    );

    // Automatically detect ALL subject columns from Source 2 (with per-subject scale inference)
    const detectedSubjectCols = inferSubjectColumnsFromSheet(
      scParsed.columns,
      scParsed.dataRows,
      mappedIndices,
      scMaxScore
    );

    // Detect split Surname (នាមត្រកូល / គោត្តនាម) + Given Name (នាមខ្លួន / នាម) and Grade + Room in Source 2 if present
    const scLabels = scParsed.columns.map((c) => c.label);
    const { surnameColIdx: scSurnameIdx, givenNameColIdx: scGivenNameIdx } =
      detectSplitNameColumns(scLabels);
    const { gradeColIdx: scGradeIdx, roomColIdx: scRoomIdx } =
      detectGradeAndRoomColumns(scLabels);

    const records: JoinedStudentScoreRecord[] = [];
    const tallSubjectSet = new Set<string>();

    // Always prefer an explicit អត្តលេខ column (e.g. [B] អត្តលេខ) in Source 2
    const explicitScIdColIdx = scLabels.findIndex((l) => {
      const low = l.trim().toLowerCase();
      return low.includes('អត្តលេខ') || low.includes('student id') || low.includes('student_id');
    });
    const autoScIdColIdx =
      explicitScIdColIdx >= 0
        ? explicitScIdColIdx
        : scColMap.studentId === '' || scColMap.studentId === undefined
        ? detect4DigitIdColumnIndex(scParsed.columns, scParsed.dataRows)
        : Number(scColMap.studentId);

    // Preserve EVERY single non-empty row from Source 2 (1:1 row parity, zero silent drops)
    scParsed.dataRows.forEach(({ cells, sheetRowNum }) => {
      const rawId =
        (explicitScIdColIdx >= 0 ? (cells[explicitScIdColIdx] || '').trim() : '') ||
        getCell(cells, 'studentId') ||
        (autoScIdColIdx >= 0 ? (cells[autoScIdColIdx] || '').trim() : '');
      const id4 = normalize4DigitStudentId(rawId);
      let rawName = getCell(cells, 'studentName');
      if (scSurnameIdx >= 0 && scGivenNameIdx >= 0) {
        const sn = (cells[scSurnameIdx] || '').trim();
        const gn = (cells[scGivenNameIdx] || '').trim();
        if (sn || gn) rawName = [sn, gn].filter(Boolean).join(' ').trim();
      }
      if (!rawName && !rawId) {
        const fallbackText = cells.find((c) => {
          const t = (c || '').trim();
          return t.length >= 2 && !/^\d+$/.test(t);
        });
        rawName = (fallbackText || `ជួរទី ${sheetRowNum}`).trim();
      }

      const byId4Hit = id4 ? studentJoinLookup.byId4.get(id4) : undefined;
      const byIdHit = !byId4Hit && rawId ? studentJoinLookup.byId.get(rawId.toLowerCase()) : undefined;
      // Only fall back to name if this Source 2 row has NO Student ID (អត្តលេខ)
      const byNameHit =
        !id4 && !rawId && rawName ? studentJoinLookup.byName.get(rawName.toLowerCase()) : undefined;
      const matched = byId4Hit || byIdHit || byNameHit;

      const studentName = matched?.fullName || rawName || `ជួរទី ${sheetRowNum}`;
      const studentId = matched?.studentId || rawId || id4 || '';
      const rawScGrade = scGradeIdx >= 0 ? (cells[scGradeIdx] || '').trim() : getCell(cells, 'gradeClass');
      const rawScRoom = scRoomIdx >= 0 ? (cells[scRoomIdx] || '').trim() : '';
      const formattedScClass = formatGradeRoomClass(rawScGrade, rawScRoom);
      const gradeClass =
        matched?.gradeClass ||
        formattedScClass ||
        scDefaultClass.trim() ||
        'មិនបញ្ជាក់ថ្នាក់';
      const subject = getCell(cells, 'subject') || scSubjectDefault;
      if (subject && subject !== 'គ្រប់មុខវិជ្ជា (សរុប)') {
        tallSubjectSet.add(subject);
      }

      const subjectScores = extractSubjectScoresFromRow(detectedSubjectCols, cells);
      let rawScore = getCell(cells, 'score');
      const rawGrade = getCell(cells, 'gradeLetter');
      let grade = computeMoeysGrade(rawScore, rawGrade, scMaxScore);

      // If no overall score/grade column is mapped, derive cleanly from Source 2 per-subject scores
      if (!grade && subjectScores.length > 0) {
        const pcts = subjectScores.map((s) => s.pct).filter((p): p is number => p !== null);
        if (pcts.length > 0) {
          const avgPct = Math.round((pcts.reduce((a, b) => a + b, 0) / pcts.length) * 10) / 10;
          grade = pctToMoeysGrade(avgPct);
          if (!rawScore) rawScore = `${avgPct}%`;
        }
      }

      const detectedWeakSubjects = subjectScores
        .filter((s) => s.needsSupport)
        .sort((a, b) => (a.pct ?? 999) - (b.pct ?? 999))
        .map((s) => `${s.subject} (${s.rawScore}${s.grade ? `·${s.grade}` : ''})`);

      const rawCells: Record<string, string> = {};
      scParsed.columns.forEach((col) => {
        rawCells[col.label] = (cells[col.index] || '').trim();
      });

      records.push({
        rowNum: sheetRowNum,
        studentId,
        studentName,
        gender: matched?.gender || '—',
        dob: matched?.dob || '',
        gradeClass,
        subject,
        rawScore,
        numericScore: parseNumericScore(rawScore),
        grade,
        matchedProfile: Boolean(matched),
        guardianName: matched?.guardianName || '',
        guardianPhone: matched?.guardianPhone || '',
        detectedWeakSubjects,
        subjectScores,
        rawCells,
      });
    });

    const detectedSubjects: Array<{ subject: string; maxScore: number }> =
      detectedSubjectCols.length > 0
        ? detectedSubjectCols.map((c) => ({ subject: c.label, maxScore: c.maxScore }))
        : Array.from(tallSubjectSet).map((subject) => ({ subject, maxScore: scMaxScore }));

    const classGroups = new Map<
      string,
      {
        gradeClass: string;
        subject: string;
        total: number;
        A: number;
        B: number;
        C: number;
        D: number;
        E: number;
        F: number;
        efNames: string[];
      }
    >();

    let totalValid = 0;
    let totalAbc = 0;
    let totalDef = 0;
    let matchedCount = 0;

    records.forEach((r) => {
      if (r.matchedProfile) matchedCount += 1;
      if (!r.grade) return;
      totalValid += 1;
      const isAbc = r.grade === 'A' || r.grade === 'B' || r.grade === 'C';
      if (isAbc) totalAbc += 1;
      else totalDef += 1;

      const grpKey = `${r.gradeClass}||${r.subject}`;
      const grp = classGroups.get(grpKey) || {
        gradeClass: r.gradeClass,
        subject: r.subject,
        total: 0,
        A: 0,
        B: 0,
        C: 0,
        D: 0,
        E: 0,
        F: 0,
        efNames: [],
      };
      grp.total += 1;
      grp[r.grade] += 1;
      if (r.grade === 'E' || r.grade === 'F') {
        grp.efNames.push(`${r.studentName} (${r.grade})`);
      }
      classGroups.set(grpKey, grp);
    });

    return {
      records,
      detectedSubjects,
      totalValid,
      totalAbc,
      totalDef,
      abcPct: totalValid > 0 ? Math.round((totalAbc / totalValid) * 1000) / 10 : 0,
      defPct: totalValid > 0 ? Math.round((totalDef / totalValid) * 1000) / 10 : 0,
      matchedCount,
      classSummaries: Array.from(classGroups.values()),
    };
  }, [scParsed.columns, scParsed.dataRows, scColMap, studentJoinLookup, scDefaultClass, scSubjectDefault, scMaxScore]);

  // Mapped Governance Book rows (Source 3)
  const bkMappedRows = useMemo(() => {
    if (!targetBook) return [];
    const today = new Date().toISOString().slice(0, 10);
    return bkParsed.dataRows
      .map(({ cells }) => {
        const rec: Record<string, string> = {};
        let anyVal = false;
        targetBook.columns.forEach((col) => {
          const idx = bkColMap[col.key];
          const val = idx !== '' && idx !== undefined ? (cells[Number(idx)] || '').trim() : '';
          if (val) anyVal = true;
          rec[col.key] = val || (col.type === 'date' ? today : '');
        });
        return anyVal ? rec : null;
      })
      .filter((r): r is Record<string, string> => r !== null);
  }, [bkParsed.dataRows, bkColMap, targetBook]);

  const hasP1Tab = Boolean(p1Book && availableTabs.some((t) => t.title === p1Book.sheetName));
  const hasP2Tab = Boolean(p2Book && availableTabs.some((t) => t.title === p2Book.sheetName));
  const hasTargetBookTab = Boolean(
    targetBook && availableTabs.some((t) => t.title === targetBook.sheetName)
  );

  // Unified 3-Source Join by 4-Digit Student ID (ប្រភពទី ១ + ប្រភពទី ២ + ប្រភពទី ៣ តាមអត្តលេខ ៤ខ្ទង់)
  const triSourceJoin = useMemo(
    () =>
      joinAllThreeSourcesBy4DigitId({
        source1Students: pulledStudentsList.allParsed,
        existingStudents,
        source2Records: joinedScoresAnalysis.records,
        source3Columns: bkParsed.columns,
        source3Rows: bkParsed.dataRows,
        source3IdColIdx: bkIdColIdx,
      }),
    [
      pulledStudentsList.allParsed,
      existingStudents,
      joinedScoresAnalysis.records,
      bkParsed.columns,
      bkParsed.dataRows,
      bkIdColIdx,
    ]
  );

  // Unified Source 3 multi-tab lookup (merges ALL Source 3 tabs including separate Khmer & Math tabs + multi-row headers)
  const mergedSource3ById4 = useMemo(() => {
    const tabsToMerge: ParsedSource3Tab[] =
      s3AllParsedTabs.length > 0
        ? s3AllParsedTabs
        : bkRawRows.length > 0
        ? [parseSource3TabSmart(bkRawRows, bkTab || 'Source3')]
        : [];
    const smartMap = mergeSource3TabsIntoLookup(tabsToMerge);
    if (smartMap.size > 0) {
      // Also preserve any entries from triSourceJoin.source3ById4 that smartMap didn't cover
      triSourceJoin.source3ById4.forEach((entry, key) => {
        if (!smartMap.has(key)) smartMap.set(key, entry);
      });
      return smartMap;
    }
    return triSourceJoin.source3ById4;
  }, [s3AllParsedTabs, bkRawRows, bkTab, triSourceJoin.source3ById4]);

  // Auto-generated Student Plan Drafts (Appendix 1.1) joining Source 1 + Source 2 + Source 3 + Homeroom Teachers
  const studentPlanDrafts = useMemo(
    () =>
      buildStudentPlanDrafts({
        source1Students: pulledStudentsList.allParsed,
        existingStudents,
        joinedScoreRecords: joinedScoresAnalysis.records,
        source3ById4: mergedSource3ById4,
        homeroomTeachersByClass,
        existingP2Rows,
        defaultSubject: scSubjectDefault,
        maxScore: scMaxScore,
      }),
    [
      pulledStudentsList.allParsed,
      existingStudents,
      joinedScoresAnalysis.records,
      mergedSource3ById4,
      homeroomTeachersByClass,
      existingP2Rows,
      scSubjectDefault,
      scMaxScore,
    ]
  );

  const handleSaveScoresSummaryToP1 = () => {
    if (!p1Book || !hasP1Tab || joinedScoresAnalysis.classSummaries.length === 0) return;
    const today = new Date().toISOString().slice(0, 10);
    const rows = joinedScoresAnalysis.classSummaries.map((grp) => {
      const abc = grp.A + grp.B + grp.C;
      const def = grp.D + grp.E + grp.F;
      const pct = grp.total > 0 ? Math.round((abc / grp.total) * 1000) / 10 : 0;
      const efPreview =
        grp.efNames.length > 0
          ? `សិស្សត្រូវបំប៉ន E/F (${grp.efNames.length} នាក់)៖ ${grp.efNames.slice(0, 6).join(', ')}`
          : 'គ្មានសិស្សនិទ្ទេស E/F';
      return {
        date: today,
        testCycle: scTestCycle,
        monthPeriod: scMonthPeriod,
        gradeClass: grp.gradeClass,
        subject: grp.subject,
        testMode: 'សរសេរផ្ទាល់លើក្រដាស',
        totalTested: String(grp.total),
        countABC: String(abc),
        countDEF: String(def),
        publishedPublicly: 'បានផ្សព្វផ្សាយ (✓)',
        remediationAction: `[ទាញពី ${scTab}!${scRange || 'A1:Z2000'}] A:${grp.A}, B:${grp.B}, C:${grp.C} (${pct}% ABC) · D:${grp.D}, E:${grp.E}, F:${grp.F} | ${efPreview}`,
      };
    });
    onImportBookEntries(p1Book, rows);
  };

  return (
    <div className="space-y-6">
      {/* Top Dual-Source Overview & Mode Switcher (shown in «ទាញសិស្ស & ពិន្ទុពី Sheet», hidden in «ផែនការសិស្ស (១.១)») */}
      {!hideSourceOverview && (
      <div className="no-print surface-card rounded-2xl p-6 space-y-5">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div>
            <p className="text-xs font-medium text-blue-700">
              ភ្ជាប់ប្រភពទិន្នន័យស្វ័យប្រវត្តិ (ប្រភពទី ១ សិស្ស + ប្រភពទី ២ ពិន្ទុ → ផែនការសិស្ស ១.១)
            </p>
            <h2 className="text-xl font-bold text-slate-900 tracking-tight mt-1">
              ទាញទិន្នន័យប្រភពទី ១ &amp; ទី ២ ស្វ័យប្រវត្តិ និងធ្វើផែនការសិស្ស
            </h2>
            <p className="text-xs text-slate-600 mt-1 max-w-3xl">
              ប្រព័ន្ធអានទិន្នន័យពី <strong className="font-semibold text-slate-900">ប្រភពទី ១ (សិស្ស)</strong> និង{' '}
              <strong className="font-semibold text-slate-900">ប្រភពទី ២ (ពិន្ទុ)</strong> ដោយស្វ័យប្រវត្តិ
              ដើម្បីផ្គូផ្គង និងចាប់ផ្តើមបង្កើតផែនការរៀនសូត្រប្រចាំឆ្នាំរបស់សិស្ស (ឧបសម្ព័ន្ធ ១.១) ភ្លាមៗ។
            </p>
          </div>

          <button
            type="button"
            disabled={isAutoSyncing}
            onClick={() => void autoSyncBothSources()}
            className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl shadow-xs inline-flex items-center gap-2 whitespace-nowrap cursor-pointer disabled:opacity-50 shrink-0 transition-colors"
          >
            {isAutoSyncing ? (
              <Loader2 className="w-3.5 h-3.5 animate-spin" />
            ) : (
              <RefreshCw className="w-3.5 h-3.5" />
            )}
            <span>
              {isAutoSyncing ? 'កំពុងទាញស្វ័យប្រវត្តិ...' : 'ទាញប្រភពទី ១, ២ & ៣ ស្វ័យប្រវត្តិ'}
            </span>
          </button>
        </div>

        {/* 5-Card Interactive Mode Switcher */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3 pt-4 border-t border-slate-100">
          <button
            type="button"
            onClick={() => setActiveTab('student-plans')}
            className={`text-left p-3.5 rounded-xl border transition-all cursor-pointer ${
              activeTab === 'student-plans'
                ? 'bg-[#0B1324] text-white border-[#0B1324] shadow-sm'
                : 'bg-slate-50/90 text-slate-900 border-slate-200/80 hover:bg-slate-100'
            }`}
          >
            <div className="flex items-center justify-between gap-2 text-xs">
              <span
                className={`font-semibold inline-flex items-center gap-1.5 ${
                  activeTab === 'student-plans' ? 'text-blue-300' : 'text-blue-700'
                }`}
              >
                <Target className="w-3.5 h-3.5" />
                <span>ផែនការសិស្ស (១.១)</span>
              </span>
              <span className="font-mono tabular-nums font-bold">
                {studentPlanDrafts.length} នាក់
              </span>
            </div>
            <p className="text-xs mt-1 truncate opacity-85">
              រៀបចំផែនការ ១ ឆ្នាំ · បោះពុម្ព &amp; រក្សាទុក ន-០២
            </p>
          </button>

          <button
            type="button"
            onClick={() => setActiveTab('tri-join')}
            className={`text-left p-3.5 rounded-xl border transition-all cursor-pointer ${
              activeTab === 'tri-join'
                ? 'bg-[#0B1324] text-white border-[#0B1324] shadow-sm'
                : 'bg-blue-50/70 text-slate-900 border-blue-200/80 hover:bg-blue-50'
            }`}
          >
            <div className="flex items-center justify-between gap-2 text-xs">
              <span
                className={`font-semibold inline-flex items-center gap-1.5 ${
                  activeTab === 'tri-join' ? 'text-blue-300' : 'text-blue-800'
                }`}
              >
                <Link2 className="w-3.5 h-3.5" />
                <span>ផ្គូផ្គង ៣ ប្រភព (៤ខ្ទង់)</span>
              </span>
              <span className="font-mono tabular-nums font-bold">
                {triSourceJoin.counts.all3}/{triSourceJoin.counts.total}
              </span>
            </div>
            <p className="text-xs mt-1 truncate opacity-85">
              ផ្គូផ្គង ១+២+៣ តាមអត្តលេខ ៤ខ្ទង់
            </p>
          </button>

          <button
            type="button"
            onClick={() => setActiveTab('students-source')}
            className={`text-left p-3.5 rounded-xl border transition-all cursor-pointer ${
              activeTab === 'students-source'
                ? 'bg-[#0B1324] text-white border-[#0B1324] shadow-sm'
                : 'bg-slate-50/90 text-slate-900 border-slate-200/80 hover:bg-slate-100'
            }`}
          >
            <div className="flex items-center justify-between gap-2 text-xs">
              <span
                className={`font-semibold inline-flex items-center gap-1.5 ${
                  activeTab === 'students-source' ? 'text-blue-300' : 'text-blue-700'
                }`}
              >
                <Users className="w-3.5 h-3.5" />
                <span>ប្រភពទី ១ · សិស្ស</span>
              </span>
              <span className="font-mono tabular-nums">
                {pulledStudentsList.allParsed.length > 0
                  ? `${pulledStudentsList.allParsed.length} នាក់`
                  : `${existingStudents.length} ក្នុងប្រព័ន្ធ`}
              </span>
            </div>
            <p className="text-xs mt-1 truncate opacity-85">
              {stuMeta
                ? `${stuMeta.title} · ${stuTab || '—'}`
                : 'ចុចដើម្បីបញ្ចូល Sheet ID សិស្ស'}
            </p>
          </button>

          <button
            type="button"
            onClick={() => setActiveTab('scores-source')}
            className={`text-left p-3.5 rounded-xl border transition-all cursor-pointer ${
              activeTab === 'scores-source'
                ? 'bg-[#0B1324] text-white border-[#0B1324] shadow-sm'
                : 'bg-slate-50/90 text-slate-900 border-slate-200/80 hover:bg-slate-100'
            }`}
          >
            <div className="flex items-center justify-between gap-2 text-xs">
              <span
                className={`font-semibold inline-flex items-center gap-1.5 ${
                  activeTab === 'scores-source' ? 'text-blue-300' : 'text-emerald-700'
                }`}
              >
                <Award className="w-3.5 h-3.5" />
                <span>ប្រភពទី ២ · ពិន្ទុ</span>
              </span>
              <span className="font-mono tabular-nums">
                {joinedScoresAnalysis.records.length > 0
                  ? `${joinedScoresAnalysis.records.length} ជួរ`
                  : 'មិនទាន់ទាញ'}
              </span>
            </div>
            <p className="text-xs mt-1 truncate opacity-85">
              {scMeta
                ? `${scMeta.title} · ${scTab || '—'}`
                : 'ចុចដើម្បីបញ្ចូល Sheet ID ពិន្ទុ'}
            </p>
          </button>

          <button
            type="button"
            onClick={() => setActiveTab('book-source')}
            className={`text-left p-3.5 rounded-xl border transition-all cursor-pointer ${
              activeTab === 'book-source'
                ? 'bg-[#0B1324] text-white border-[#0B1324] shadow-sm'
                : 'bg-slate-50/90 text-slate-900 border-slate-200/80 hover:bg-slate-100'
            }`}
          >
            <div className="flex items-center justify-between gap-2 text-xs">
              <span
                className={`font-semibold inline-flex items-center gap-1.5 ${
                  activeTab === 'book-source' ? 'text-blue-300' : 'text-violet-700'
                }`}
              >
                <BookOpen className="w-3.5 h-3.5" />
                <span>ប្រភពទី ៣</span>
              </span>
              <span className="font-mono tabular-nums">
                {bkLoading
                  ? 'កំពុងទាញ...'
                  : bkParsed.dataRows.length > 0
                  ? `${bkParsed.dataRows.length} ជួរ · ${bkParsed.columns.length} ជួរឈរ`
                  : 'រួចរាល់'}
              </span>
            </div>
            <p className="text-xs mt-1 truncate opacity-85">
              {bkMeta
                ? `${bkMeta.title} · ${bkTab || '—'}`
                : `Sheet ID: ${DEFAULT_SOURCE3_SHEET_ID}`}
            </p>
          </button>
        </div>
      </div>
      )}

      {/* =================================================================== */}
      {/* TAB 0: AUTOMATIC STUDENT PLAN BUILDER (SOURCE 1 + 2 + 3 → ១.១)      */}
      {/* =================================================================== */}
      {activeTab === 'student-plans' && (
        <StudentPlanBuilder
          drafts={studentPlanDrafts}
          schoolTitle={currentSpreadsheet.title}
          schoolProfile={schoolProfile}
          p2Book={p2Book}
          hasP2Tab={hasP2Tab}
          isAutoSyncing={isAutoSyncing || stuLoading || scLoading || bkLoading}
          lastSyncedAt={lastSyncedAt}
          source1Summary={{
            connected: Boolean(stuMeta || existingStudents.length > 0),
            title: stuMeta?.title || currentSpreadsheet.title,
            tab: stuTab || 'Students',
            count:
              pulledStudentsList.allParsed.length > 0
                ? pulledStudentsList.allParsed.length
                : existingStudents.length,
            error: stuError ? stuError.titleKm : null,
          }}
          source2Summary={{
            connected: Boolean(scMeta && scParsed.dataRows.length > 0),
            sheetInput: scSheetInput,
            title: scMeta?.title || '',
            tab: scTab || '',
            count: joinedScoresAnalysis.records.length,
            matchedCount: joinedScoresAnalysis.matchedCount,
            subjects: joinedScoresAnalysis.detectedSubjects,
            error: scError ? scError.titleKm : null,
          }}
          source3Summary={{
            connected: Boolean(bkMeta && bkParsed.dataRows.length > 0),
            title: bkMeta?.title || '',
            tab: bkTab || '',
            count: bkParsed.dataRows.length,
            columnsCount: bkParsed.columns.length,
            matchedAll3: triSourceJoin.counts.all3,
            matchedS1S3: triSourceJoin.counts.s1AndS3,
            error: bkError ? bkError.titleKm : null,
          }}
          source2ExactColumns={scParsed.columns}
          source2ExactRows={scParsed.dataRows}
          source1Tabs={(stuMeta?.tabs || currentSpreadsheet.tabs).map((t) => t.title)}
          selectedHomeroomTab={homeroomTab}
          homeroomMatchedClassCount={Object.keys(homeroomTeachersByClass).length}
          isLoadingHomeroom={homeroomLoading}
          onSelectHomeroomTab={handleSelectHomeroomTab}
          currentSpreadsheet={currentSpreadsheet}
          onAutoSyncBoth={(overrideScoreId) => autoSyncBothSources(overrideScoreId)}
          onScoreSheetInputChange={setScSheetInput}
          onOpenSourceTab={(tab) => {
            if (hideSourceOverview) {
              pendingTabRef.current = tab;
              setActiveTab(tab);
              onNavigateToSheetImport?.();
              return;
            }
            setActiveTab(tab);
          }}
          onSavePlansToP2={onImportBookEntries}
          onInitializeMissingTabs={onInitializeMissingTabs}
        />
      )}

      {/* =================================================================== */}
      {/* TAB 0.5: UNIFIED 3-SOURCE MATCHING BY 4-DIGIT STUDENT ID (អត្តលេខ ៤ខ្ទង់) */}
      {/* =================================================================== */}
      {activeTab === 'tri-join' && (() => {
        const s1Cols = pulledStudentsList.columns.length > 0
          ? pulledStudentsList.columns.map((c) => c.label)
          : ['អត្តលេខ', 'ឈ្មោះសិស្ស', 'ភេទ', 'ថ្នាក់'];
        const s2Cols = scParsed.columns.map((c) => c.label);
        const s3Cols = bkParsed.columns.map((c) => c.label);

        const q = triSearch.trim().toLowerCase();
        const qId4 = normalize4DigitStudentId(triSearch);
        const filteredTriRows = triSourceJoin.records.filter((r) => {
          if (triFilter === 'all3' && !(r.hasSource1 && r.hasSource2 && r.hasSource3)) return false;
          if (triFilter === 'missing-s2' && !(r.hasSource1 && !r.hasSource2)) return false;
          if (triFilter === 'missing-s3' && !(r.hasSource1 && !r.hasSource3)) return false;
          if (triFilter === 'unmatched-s1' && r.hasSource1) return false;
          if (!q) return true;
          return (
            r.studentId4.includes(q) ||
            (qId4 && r.studentId4 === qId4) ||
            r.rawId.toLowerCase().includes(q) ||
            r.studentName.toLowerCase().includes(q) ||
            r.gradeClass.toLowerCase().includes(q) ||
            r.source3Summary.toLowerCase().includes(q)
          );
        });

        const buildTriExportColumns = (): AppendixExportColumn[] => {
          if (triViewMode === 'summary') {
            return [
              { key: 'studentId4', label: 'អត្តលេខ (៤ខ្ទង់)', width: 14, align: 'center' },
              { key: 'studentName', label: 'ឈ្មោះសិស្ស', width: 24 },
              { key: 'gender', label: 'ភេទ', width: 8, align: 'center' },
              { key: 'gradeClass', label: 'ថ្នាក់', width: 12, align: 'center' },
              { key: 'matchStatus', label: 'ស្ថានភាពផ្គូផ្គង (១+២+៣)', width: 20, align: 'center' },
              { key: 'baselineScore', label: 'ពិន្ទុ (ប្រភពទី ២)', width: 14, align: 'right' },
              { key: 'baselineGrade', label: 'និទ្ទេស', width: 10, align: 'center' },
              { key: 'source3Summary', label: 'ទិន្នន័យប្រភពទី ៣', width: 40 },
            ];
          }
          const cols: AppendixExportColumn[] = [
            { key: 'studentId4', label: 'អត្តលេខ (៤ខ្ទង់)', width: 14, align: 'center' },
            { key: 'matchStatus', label: 'ស្ថានភាព ១+២+៣', width: 16, align: 'center' },
          ];
          s1Cols.forEach((lbl, i) => cols.push({ key: `s1_${i}`, label: `[១] ${lbl}`, width: 18 }));
          s2Cols.forEach((lbl, i) => cols.push({ key: `s2_${i}`, label: `[២] ${lbl}`, width: 16 }));
          s3Cols.forEach((lbl, i) => cols.push({ key: `s3_${i}`, label: `[៣] ${lbl}`, width: 18 }));
          return cols;
        };

        const buildTriExportRows = () =>
          filteredTriRows.map((r) => {
            const matchFlags = [
              r.hasSource1 ? '១' : null,
              r.hasSource2 ? '២' : null,
              r.hasSource3 ? '៣' : null,
            ]
              .filter(Boolean)
              .join('+');
            const matchStatus =
              r.hasSource1 && r.hasSource2 && r.hasSource3
                ? 'គ្រប់ ៣ ប្រភព (១+២+៣)'
                : `មានប្រភព ${matchFlags}`;
            if (triViewMode === 'summary') {
              return {
                studentId4: r.studentId4 || '—',
                studentName: r.studentName,
                gender: r.gender,
                gradeClass: r.gradeClass,
                matchStatus,
                baselineScore: r.baselineScore || '—',
                baselineGrade: r.baselineGrade || '—',
                source3Summary: r.source3Summary || '—',
              };
            }
            const obj: Record<string, string> = {
              studentId4: r.studentId4 || '—',
              matchStatus,
            };
            s1Cols.forEach((lbl, i) => {
              obj[`s1_${i}`] = r.source1Cells[lbl] || '';
            });
            s2Cols.forEach((lbl, i) => {
              obj[`s2_${i}`] = r.source2Cells[lbl] || '';
            });
            s3Cols.forEach((lbl, i) => {
              obj[`s3_${i}`] = r.source3Cells[lbl] || '';
            });
            return obj;
          });

        return (
          <div className="space-y-5">
            {/* 4 Quantitative KPI Cards */}
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              <div className="surface-card rounded-2xl p-4">
                <p className="text-xs text-slate-500">សិស្សសរុប (ផ្គូផ្គងតាមអត្តលេខ ៤ខ្ទង់)</p>
                <p className="text-2xl font-bold font-mono tabular-nums text-slate-900 mt-1.5">
                  {triSourceJoin.counts.total}
                  <span className="text-xs font-sans font-normal text-slate-500 ml-1.5">នាក់</span>
                </p>
                <p className="text-[11px] text-slate-500 mt-1">
                  គ្មានអត្តលេខ ៤ខ្ទង់៖{' '}
                  <span className="font-mono font-semibold text-slate-700">
                    {triSourceJoin.counts.missingIdCount}
                  </span>
                </p>
              </div>

              <div className="surface-card rounded-2xl p-4 border-emerald-200/80">
                <p className="text-xs text-emerald-700 font-semibold">ផ្គូផ្គងគ្រប់ទាំង ៣ ប្រភព (១ + ២ + ៣)</p>
                <p className="text-2xl font-bold font-mono tabular-nums text-emerald-700 mt-1.5">
                  {triSourceJoin.counts.all3}
                  <span className="text-xs font-sans font-normal text-slate-500 ml-1.5">នាក់</span>
                </p>
                <p className="text-[11px] text-slate-500 mt-1">
                  ត្រូវគ្នា ១០០% តាមអត្តលេខ ៤ខ្ទង់
                </p>
              </div>

              <div className="surface-card rounded-2xl p-4">
                <p className="text-xs text-blue-700 font-medium">ផ្គូផ្គង ប្រភពទី ១ + ប្រភពទី ២</p>
                <p className="text-2xl font-bold font-mono tabular-nums text-blue-700 mt-1.5">
                  {triSourceJoin.counts.s1AndS2}
                  <span className="text-xs font-sans font-normal text-slate-500 ml-1.5">នាក់</span>
                </p>
                <p className="text-[11px] text-slate-500 mt-1">
                  ព័ត៌មានសិស្ស + ពិន្ទុតាមមុខវិជ្ជា
                </p>
              </div>

              <div className="surface-card rounded-2xl p-4">
                <p className="text-xs text-violet-700 font-medium">ផ្គូផ្គង ប្រភពទី ១ + ប្រភពទី ៣</p>
                <p className="text-2xl font-bold font-mono tabular-nums text-violet-700 mt-1.5">
                  {triSourceJoin.counts.s1AndS3}
                  <span className="text-xs font-sans font-normal text-slate-500 ml-1.5">នាក់</span>
                </p>
                <p className="text-[11px] text-slate-500 mt-1">
                  ព័ត៌មានសិស្ស + ទិន្នន័យប្រភពទី ៣
                </p>
              </div>
            </div>

            {/* 4-Digit ID Key Column Configuration Across All 3 Sources */}
            <div className="surface-card rounded-2xl p-5 space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div>
                  <h3 className="text-sm font-bold text-slate-900 inline-flex items-center gap-1.5">
                    <Link2 className="w-4 h-4 text-blue-700" />
                    <span>ជួរឈរ «អត្តលេខ ៤ខ្ទង់» សម្រាប់ផ្គូផ្គងទាំង ៣ ប្រភព</span>
                  </h3>
                  <p className="text-xs text-slate-600 mt-0.5">
                    ប្រព័ន្ធបំប្លែងលេខខ្មែរ/ឡាតាំង និងបំពេញសូន្យខាងមុខជា ៤ខ្ទង់ដោយស្វ័យប្រវត្តិ (ឧ. <span className="font-mono">42</span>, <span className="font-mono">០០៤២</span>, <span className="font-mono">ST-0042</span> → <span className="font-mono font-bold text-blue-800">0042</span>)។
                  </p>
                </div>
                <ExcelPdfToolbar
                  compact
                  onExportExcel={() => {
                    const today = new Date().toISOString().slice(0, 10);
                    exportTableToAppendixExcel({
                      filename: `ផ្គូផ្គង_៣ប្រភព_អត្តលេខ៤ខ្ទង់_${today}.xlsx`,
                      sheetName: 'TriSource_4DigitID',
                      appendixCode: 'ផ្គូផ្គងទិន្នន័យ ៣ ប្រភព · អត្តលេខ ៤ខ្ទង់',
                      titleKm: 'តារាងផ្គូផ្គងទិន្នន័យសិស្សទាំង ៣ ប្រភព តាមរយៈអត្តលេខ ៤ខ្ទង់',
                      subtitleKm: `គ្រប់ ៣ ប្រភព៖ ${triSourceJoin.counts.all3} នាក់ · សរុប៖ ${filteredTriRows.length} នាក់`,
                      schoolTitle: currentSpreadsheet.title,
                      schoolProfile,
                      columns: buildTriExportColumns(),
                      rows: buildTriExportRows(),
                    });
                  }}
                  onExportPdf={() => {
                    const cols = buildTriExportColumns();
                    const rows = buildTriExportRows();
                    const maxColsPerChunk = 10;
                    const sections: Array<{
                      heading: string;
                      kind: 'table';
                      columns: AppendixExportColumn[];
                      rows: Array<Record<string, string>>;
                    }> = [];
                    for (let i = 0; i < cols.length; i += maxColsPerChunk) {
                      const part = cols.slice(i, i + maxColsPerChunk);
                      const partNum = Math.floor(i / maxColsPerChunk) + 1;
                      const totalParts = Math.ceil(cols.length / maxColsPerChunk);
                      sections.push({
                        heading:
                          totalParts > 1
                            ? `ផ្នែកទី ${partNum}/${totalParts} (ជួរឈរ ${i + 1}–${Math.min(i + maxColsPerChunk, cols.length)})`
                            : `តារាងផ្គូផ្គង ៣ ប្រភពតាមអត្តលេខ ៤ខ្ទង់ (${rows.length} នាក់)`,
                        kind: 'table',
                        columns: part,
                        rows,
                      });
                    }
                    exportOfficialAppendixPdf({
                      titleKm: 'តារាងផ្គូផ្គងទិន្នន័យសិស្សទាំង ៣ ប្រភព តាមរយៈអត្តលេខ ៤ខ្ទង់',
                      subtitleKm: `ប្រភពទី ១ (${stuMeta?.title || 'សិស្ស'}) + ប្រភពទី ២ (${scMeta?.title || 'ពិន្ទុ'}) + ប្រភពទី ៣ (${bkMeta?.title || DEFAULT_SOURCE3_SHEET_ID})`,
                      appendixCode: 'ផ្គូផ្គង ៣ ប្រភព · អត្តលេខ ៤ខ្ទង់',
                      schoolTitle: currentSpreadsheet.title,
                      schoolProfile,
                      orientation: 'landscape',
                      kpis: [
                        { label: 'សិស្សសរុប', value: `${triSourceJoin.counts.total} នាក់` },
                        { label: 'គ្រប់ ៣ ប្រភព (១+២+៣)', value: `${triSourceJoin.counts.all3} នាក់` },
                        { label: 'ប្រភព ១+២', value: `${triSourceJoin.counts.s1AndS2} នាក់` },
                        { label: 'ប្រភព ១+៣', value: `${triSourceJoin.counts.s1AndS3} នាក់` },
                      ],
                      sections,
                    });
                  }}
                />
              </div>

              <div className="grid grid-cols-1 md:grid-cols-3 gap-3">
                <div className="p-3 rounded-xl bg-blue-50/50 border border-blue-200/70 space-y-1.5">
                  <label className="block text-xs font-bold text-blue-900">
                    ជួរឈរអត្តលេខ ៤ខ្ទង់ — ប្រភពទី ១ ({stuParsed.dataRows.length} ជួរ)
                  </label>
                  <select
                    value={stuColMap.studentId ?? ''}
                    onChange={(e) =>
                      setStuColMap((prev) => ({ ...prev, studentId: e.target.value }))
                    }
                    className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg"
                  >
                    <option value="">-- ជ្រើសជួរឈរអត្តលេខ --</option>
                    {stuParsed.columns.map((c) => (
                      <option key={c.index} value={String(c.index)}>
                        [{c.colLetter}] {c.label}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="p-3 rounded-xl bg-emerald-50/50 border border-emerald-200/70 space-y-1.5">
                  <label className="block text-xs font-bold text-emerald-900">
                    ជួរឈរអត្តលេខ ៤ខ្ទង់ — ប្រភពទី ២ ({scParsed.dataRows.length} ជួរ)
                  </label>
                  <select
                    value={scColMap.studentId ?? ''}
                    onChange={(e) =>
                      setScColMap((prev) => ({ ...prev, studentId: e.target.value }))
                    }
                    className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg"
                  >
                    <option value="">-- ជ្រើសជួរឈរអត្តលេខ --</option>
                    {scParsed.columns.map((c) => (
                      <option key={c.index} value={String(c.index)}>
                        [{c.colLetter}] {c.label}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="p-3 rounded-xl bg-violet-50/50 border border-violet-200/70 space-y-1.5">
                  <label className="block text-xs font-bold text-violet-900">
                    ជួរឈរអត្តលេខ ៤ខ្ទង់ — ប្រភពទី ៣ ({bkParsed.dataRows.length} ជួរ)
                  </label>
                  <select
                    value={bkIdColIdx >= 0 ? String(bkIdColIdx) : ''}
                    onChange={(e) =>
                      setBkIdColIdx(e.target.value === '' ? -1 : Number(e.target.value))
                    }
                    className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg"
                  >
                    <option value="">-- ជ្រើសជួរឈរអត្តលេខ --</option>
                    {bkParsed.columns.map((c) => (
                      <option key={c.index} value={String(c.index)}>
                        [{c.colLetter}] {c.label}
                      </option>
                    ))}
                  </select>
                </div>
              </div>

              {/* Filter Bar + View Switcher + Search */}
              <div className="flex flex-wrap items-center justify-between gap-3 pt-2 border-t border-slate-100">
                <div className="flex flex-wrap items-center gap-1.5">
                  {[
                    { id: 'all' as const, label: `ទាំងអស់ (${triSourceJoin.counts.total})` },
                    { id: 'all3' as const, label: `គ្រប់ ៣ ប្រភព (${triSourceJoin.counts.all3})` },
                    { id: 'missing-s2' as const, label: 'ខ្វះប្រភពទី ២' },
                    { id: 'missing-s3' as const, label: 'ខ្វះប្រភពទី ៣' },
                    { id: 'unmatched-s1' as const, label: 'គ្មានក្នុងប្រភពទី ១' },
                  ].map((f) => (
                    <button
                      key={f.id}
                      type="button"
                      onClick={() => setTriFilter(f.id)}
                      className={`px-2.5 py-1 text-xs rounded-lg border transition-colors cursor-pointer ${
                        triFilter === f.id
                          ? 'bg-[#0B1324] text-white border-[#0B1324] font-semibold'
                          : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                      }`}
                    >
                      {f.label}
                    </button>
                  ))}
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <div className="inline-flex items-center p-0.5 bg-slate-100 rounded-lg text-xs">
                    <button
                      type="button"
                      onClick={() => setTriViewMode('summary')}
                      className={`px-2.5 py-1 rounded-md cursor-pointer ${
                        triViewMode === 'summary'
                          ? 'bg-white text-slate-900 font-semibold shadow-2xs'
                          : 'text-slate-600'
                      }`}
                    >
                      សង្ខេប ៣ ប្រភព
                    </button>
                    <button
                      type="button"
                      onClick={() => setTriViewMode('all-columns')}
                      className={`px-2.5 py-1 rounded-md cursor-pointer ${
                        triViewMode === 'all-columns'
                          ? 'bg-white text-slate-900 font-semibold shadow-2xs'
                          : 'text-slate-600'
                      }`}
                    >
                      គ្រប់ជួរឈរ (១+២+៣)
                    </button>
                  </div>

                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                    <input
                      type="text"
                      value={triSearch}
                      onChange={(e) => setTriSearch(e.target.value)}
                      placeholder="ស្វែងរកអត្តលេខ ៤ខ្ទង់ ឬឈ្មោះ..."
                      className="pl-8 pr-3 py-1.5 text-xs bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-600 w-56"
                    />
                  </div>
                </div>
              </div>

              {/* Unified 3-Source Table */}
              {triViewMode === 'summary' ? (
                <div className="overflow-auto max-h-[580px] border border-slate-200 rounded-xl">
                  <table className="w-full text-xs text-left border-collapse">
                    <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200 sticky top-0 z-10">
                      <tr>
                        <th className="px-2.5 py-2.5 font-mono text-slate-400 bg-slate-50">#</th>
                        <th className="px-3 py-2.5 bg-slate-50 whitespace-nowrap">អត្តលេខ ៤ខ្ទង់</th>
                        <th className="px-3 py-2.5 bg-slate-50 whitespace-nowrap">ស្ថានភាពផ្គូផ្គង</th>
                        <th className="px-3 py-2.5 bg-blue-50/70 text-blue-900 whitespace-nowrap">ប្រភពទី ១ · ឈ្មោះ &amp; ថ្នាក់</th>
                        <th className="px-3 py-2.5 bg-emerald-50/70 text-emerald-900 whitespace-nowrap">ប្រភពទី ២ · ពិន្ទុ &amp; មុខវិជ្ជា</th>
                        <th className="px-3 py-2.5 bg-violet-50/70 text-violet-900 whitespace-nowrap">ប្រភពទី ៣ · ទិន្នន័យផ្គូផ្គង</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 bg-white">
                      {filteredTriRows.map((r, idx) => (
                        <tr key={r.key} className="hover:bg-blue-50/30">
                          <td className="px-2.5 py-2.5 font-mono text-slate-400">{idx + 1}</td>
                          <td className="px-3 py-2.5 whitespace-nowrap">
                            {r.studentId4 ? (
                              <span className="inline-block px-2 py-0.5 font-mono font-bold text-blue-900 bg-blue-50 border border-blue-200 rounded-md">
                                {r.studentId4}
                              </span>
                            ) : (
                              <span className="text-slate-400">គ្មានលេខ</span>
                            )}
                          </td>
                          <td className="px-3 py-2.5 whitespace-nowrap">
                            <div className="inline-flex items-center gap-1 font-mono text-[10px] font-bold">
                              <span
                                className={`px-1.5 py-0.5 rounded border ${
                                  r.hasSource1
                                    ? 'bg-blue-50 text-blue-800 border-blue-200'
                                    : 'bg-slate-50 text-slate-300 border-slate-200'
                                }`}
                              >
                                ១
                              </span>
                              <span
                                className={`px-1.5 py-0.5 rounded border ${
                                  r.hasSource2
                                    ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                                    : 'bg-slate-50 text-slate-300 border-slate-200'
                                }`}
                              >
                                ២
                              </span>
                              <span
                                className={`px-1.5 py-0.5 rounded border ${
                                  r.hasSource3
                                    ? 'bg-violet-50 text-violet-800 border-violet-200'
                                    : 'bg-slate-50 text-slate-300 border-slate-200'
                                }`}
                              >
                                ៣
                              </span>
                            </div>
                          </td>
                          <td className="px-3 py-2.5">
                            <p className="font-semibold text-slate-900">{r.studentName}</p>
                            <p className="text-[11px] text-slate-500">
                              {r.gender} · ថ្នាក់ {r.gradeClass}
                              {r.guardianPhone ? ` · ${r.guardianPhone}` : ''}
                            </p>
                          </td>
                          <td className="px-3 py-2.5">
                            {r.hasSource2 ? (
                              <div className="space-y-1">
                                <span className="font-mono font-bold text-slate-900">
                                  {r.baselineGrade ? `និទ្ទេស ${r.baselineGrade}` : ''}
                                  {r.baselineScore ? ` (${r.baselineScore})` : ''}
                                </span>
                                {r.subjectScores.length > 0 && (
                                  <div className="flex flex-wrap gap-1">
                                    {r.subjectScores.slice(0, 4).map((sub) => (
                                      <span
                                        key={sub.subject}
                                        className="px-1.5 py-0.5 rounded bg-slate-100 text-slate-700 text-[10px]"
                                      >
                                        {sub.subject}: <strong className="font-mono">{sub.rawScore}</strong>
                                      </span>
                                    ))}
                                    {r.subjectScores.length > 4 && (
                                      <span className="text-[10px] text-slate-500">
                                        +{r.subjectScores.length - 4} មុខវិជ្ជា
                                      </span>
                                    )}
                                  </div>
                                )}
                              </div>
                            ) : (
                              <span className="text-slate-400">—</span>
                            )}
                          </td>
                          <td className="px-3 py-2.5 max-w-[340px]">
                            {r.hasSource3 ? (
                              <p className="text-slate-700 truncate" title={r.source3Summary}>
                                {r.source3Summary || '✓ មានក្នុងប្រភពទី ៣'}
                              </p>
                            ) : (
                              <span className="text-slate-400">—</span>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              ) : (
                <div className="overflow-auto max-h-[580px] border border-slate-200 rounded-xl">
                  <table className="w-full text-xs text-left border-collapse">
                    <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200 sticky top-0 z-10">
                      <tr>
                        <th className="px-3 py-2.5 bg-slate-100 border-r border-slate-200 sticky left-0 z-20 whitespace-nowrap">
                          អត្តលេខ ៤ខ្ទង់
                        </th>
                        <th className="px-2.5 py-2.5 bg-slate-50 border-r border-slate-200 whitespace-nowrap">
                          ១+២+៣
                        </th>
                        {s1Cols.map((lbl, i) => (
                          <th key={`h1-${i}`} className="px-3 py-2.5 bg-blue-50/80 text-blue-900 whitespace-nowrap">
                            [១] {lbl}
                          </th>
                        ))}
                        {s2Cols.map((lbl, i) => (
                          <th key={`h2-${i}`} className="px-3 py-2.5 bg-emerald-50/80 text-emerald-900 whitespace-nowrap">
                            [២] {lbl}
                          </th>
                        ))}
                        {s3Cols.map((lbl, i) => (
                          <th key={`h3-${i}`} className="px-3 py-2.5 bg-violet-50/80 text-violet-900 whitespace-nowrap">
                            [៣] {lbl}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 bg-white">
                      {filteredTriRows.map((r) => (
                        <tr key={r.key} className="hover:bg-blue-50/30">
                          <td className="px-3 py-2 font-mono font-bold text-blue-900 bg-white border-r border-slate-200 sticky left-0 whitespace-nowrap">
                            {r.studentId4 || '—'}
                          </td>
                          <td className="px-2.5 py-2 font-mono text-[10px] border-r border-slate-200 whitespace-nowrap">
                            {[r.hasSource1 ? '១' : '·', r.hasSource2 ? '២' : '·', r.hasSource3 ? '៣' : '·'].join('')}
                          </td>
                          {s1Cols.map((lbl, i) => (
                            <td key={`c1-${i}`} className="px-3 py-2 whitespace-nowrap max-w-[200px] truncate" title={r.source1Cells[lbl] || ''}>
                              {r.source1Cells[lbl] || '—'}
                            </td>
                          ))}
                          {s2Cols.map((lbl, i) => (
                            <td key={`c2-${i}`} className="px-3 py-2 whitespace-nowrap max-w-[200px] truncate" title={r.source2Cells[lbl] || ''}>
                              {r.source2Cells[lbl] || '—'}
                            </td>
                          ))}
                          {s3Cols.map((lbl, i) => (
                            <td key={`c3-${i}`} className="px-3 py-2 whitespace-nowrap max-w-[200px] truncate" title={r.source3Cells[lbl] || ''}>
                              {r.source3Cells[lbl] || '—'}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          </div>
        );
      })()}

      {/* =================================================================== */}
      {/* TAB 1: STUDENT INFORMATION FROM SHEET #1                            */}
      {/* =================================================================== */}
      {activeTab === 'students-source' && (
        <div className="space-y-5">
          <SourcePickerPanel
            title="ប្រភពទី ១ · ភ្ជាប់ Google Sheet ព័ត៌មានសិស្ស"
            subtitle="បិទភ្ជាប់ Sheet ID បញ្ជីសិស្ស → ចុច «បង្ហាញសន្លឹកទាំងអស់» → ជ្រើសរើសសន្លឹក (Tab) និង Range រួចទាញទិន្នន័យ។"
            sheetInput={stuSheetInput}
            onSheetInputChange={setStuSheetInput}
            sheetPlaceholder="បិទភ្ជាប់ Sheet ID ឬ URL នៃបញ្ជីសិស្ស..."
            quickShortcuts={[
              {
                label: 'ប្រើឯកសារសាលាបច្ចុប្បន្ន',
                onClick: () => {
                  setStuSheetInput(currentSpreadsheet.spreadsheetId);
                  setStuMeta(currentSpreadsheet);
                  setStuTab(currentSpreadsheet.tabs[0]?.title || '');
                },
              },
            ]}
            meta={stuMeta}
            selectedTab={stuTab}
            onSelectTab={setStuTab}
            rangeInput={stuRange}
            onRangeInputChange={setStuRange}
            rangePlaceholder="ទុកទំនេរ = អានគ្រប់ជួរឈរទាំងអស់ (ឬឧ. A1:AF500)"
            firstRowIsHeader={stuFirstHeader}
            onFirstRowIsHeaderChange={(checked) => {
              setStuFirstHeader(checked);
              saveDualConfig({ studentFirstRowHeader: checked });
            }}
            resolvedRange={stuResolvedRange}
            isLoadingTabs={stuTabsLoading}
            isLoadingData={stuLoading}
            error={stuError}
            onLoadTabs={() => void loadStudentTabs()}
            onReadRange={(tab, rng) => void loadStudentRange(tab, rng)}
            onReauthorizeSheets={async () => {
              const newTok = await onReauthorizeSheets();
              if (newTok) {
                await loadStudentTabs(undefined, newTok);
              }
            }}
            readButtonLabel="ទាញព័ត៌មានសិស្ស"
            rawPreviewColumns={stuParsed.columns}
            rawPreviewRows={stuParsed.dataRows}
          />

          {stuParsed.dataRows.length > 0 && (
            <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <h4 className="text-sm font-bold text-slate-900">
                  ផ្គូផ្គងជួរឈរព័ត៌មានសិស្ស ({stuParsed.dataRows.length} ជួរទាញបានពីសន្លឹក «{stuTab}»)
                </h4>
                <div className="flex flex-wrap items-center gap-3">
                  <input
                    type="text"
                    value={stuDefaultGrade}
                    onChange={(e) => {
                      setStuDefaultGrade(e.target.value);
                      saveDualConfig({ studentDefaultGrade: e.target.value });
                    }}
                    placeholder="ថ្នាក់លំនាំដើម (ឧ. ៩A)"
                    className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-md w-44"
                  />
                  <label className="inline-flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={stuSkipDuplicates}
                      onChange={(e) => setStuSkipDuplicates(e.target.checked)}
                      className="rounded border-slate-300"
                    />
                    <span>រំលងសិស្សស្ទួន</span>
                  </label>
                </div>
              </div>

              {/* Active Master Confirmation Notice */}
              <div className="p-3.5 bg-emerald-50/90 border border-emerald-200 rounded-xl flex flex-wrap items-center justify-between gap-3 text-xs text-emerald-950">
                <div className="flex items-center gap-2">
                  <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
                  <span>
                    <strong>ប្រភពទី ១ កំពុងដំណើរការជាព័ត៌មានសិស្សសម្រេចក្នុងប្រព័ន្ធទាំងមូល៖</strong>{' '}
                    ទិន្នន័យសិស្ស{' '}
                    <span className="font-mono font-bold">{pulledStudentsList.allParsed.length}</span>{' '}
                    នាក់ និងព័ត៌មានទាំង{' '}
                    <span className="font-mono font-bold">{pulledStudentsList.columns.length}</span>{' '}
                    ជួរឈរ ត្រូវបានបង្ហាញស្វ័យប្រវត្តិក្នុងផ្ទាំងទិន្នន័យសិស្ស វត្តមាន ផែនការសិស្ស និងសៀវភៅទាំង ១២។
                  </span>
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                {STUDENT_FIELDS.map((f) => (
                  <div key={f.key} className="p-3 border border-slate-200 rounded-lg bg-slate-50/50">
                    <label className="block text-xs font-semibold text-slate-800 mb-1">
                      {f.labelKm}
                      {f.required && <span className="text-rose-600 ml-1">*</span>}
                    </label>
                    <select
                      value={stuColMap[f.key] ?? ''}
                      onChange={(e) => {
                        const nextMap = { ...stuColMap, [f.key]: e.target.value };
                        setStuColMap(nextMap);
                        saveDualConfig({ studentColMap: nextMap });
                      }}
                      className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white"
                    >
                      <option value="">-- ទុកទំនេរ --</option>
                      {stuParsed.columns.map((c) => (
                        <option key={c.index} value={String(c.index)}>
                          [{c.colLetter}] {c.label}
                        </option>
                      ))}
                    </select>
                  </div>
                ))}
              </div>

              {/* Full ALL-row, ALL-column table of Source 1 authoritative students */}
              <div className="overflow-auto max-h-[460px] border border-slate-200 rounded-lg">
                <table className="w-full text-xs text-left border-collapse">
                  <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200 sticky top-0 z-10">
                    <tr>
                      <th className="px-2.5 py-2 font-mono text-slate-400 bg-slate-50 whitespace-nowrap">#</th>
                      {pulledStudentsList.columns.map((col) => (
                        <th key={col.index} className="px-3 py-2 whitespace-nowrap bg-slate-50">
                          <span className="font-mono text-[10px] text-blue-700 mr-1">
                            [{col.colLetter}]
                          </span>
                          <span>{col.label}</span>
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200 bg-white">
                    {pulledStudentsList.allWithRows.map((s, idx) => (
                      <tr key={s.rowNumber || idx} className="hover:bg-blue-50/30">
                        <td className="px-2.5 py-2 font-mono text-slate-400 whitespace-nowrap">
                          {idx + 1}
                        </td>
                        {pulledStudentsList.columns.map((col) => (
                          <td
                            key={col.index}
                            className="px-3 py-2 text-slate-800 whitespace-nowrap max-w-[220px] truncate"
                            title={s.extraFields?.[col.label] || ''}
                          >
                            {s.extraFields?.[col.label] || '—'}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div className="pt-4 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3">
                <p className="text-xs text-slate-600">
                  ព័ត៌មានសិស្សសម្រេចសរុប{' '}
                  <span className="font-mono font-bold text-slate-900">
                    {pulledStudentsList.allParsed.length}
                  </span>{' '}
                  នាក់ ·{' '}
                  <span className="font-mono font-bold text-blue-700">
                    {pulledStudentsList.columns.length}
                  </span>{' '}
                  ជួរឈរព័ត៌មានពេញលេញ
                </p>
                <div className="flex flex-wrap items-center gap-2.5">
                  <button
                    type="button"
                    onClick={() => setActiveTab('student-plans')}
                    className="px-4 py-2 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-xl inline-flex items-center gap-1.5 cursor-pointer transition-colors"
                  >
                    <Target className="w-3.5 h-3.5" />
                    <span>ចាប់ផ្តើមធ្វើផែនការសិស្ស (១.១)</span>
                    <ArrowRight className="w-3.5 h-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => setActiveTab('scores-source')}
                    className="px-4 py-2 text-xs font-semibold text-blue-900 bg-blue-50 border border-blue-200 hover:bg-blue-100 rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
                  >
                    <span>បន្តទៅប្រភពទី ២ (ពិន្ទុ)</span>
                    <ArrowRight className="w-3.5 h-3.5" />
                  </button>
                  {onMirrorColumnsToSystemSheet && pulledStudentsList.columns.length > 0 && (
                    <button
                      type="button"
                      onClick={() =>
                        onMirrorColumnsToSystemSheet(
                          pulledStudentsList.columns,
                          pulledStudentsList.allParsed
                        )
                      }
                      className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl inline-flex items-center gap-1.5 cursor-pointer transition-colors"
                    >
                      <Columns3 className="w-3.5 h-3.5" />
                      <span>
                        បង្កើត {pulledStudentsList.columns.length} ជួរឈរក្នុងផ្ទាំង Students ដូចប្រភពទី ១
                      </span>
                    </button>
                  )}
                  {!onMirrorColumnsToSystemSheet && hasStudentsTab && pulledStudentsList.newOnly.length > 0 && (
                    <button
                      type="button"
                      onClick={() => onImportStudents(pulledStudentsList.newOnly)}
                      className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-xl inline-flex items-center gap-1.5 cursor-pointer"
                    >
                      <Download className="w-3.5 h-3.5" />
                      <span>ចម្លងបម្រុងចូល Tab Students ({pulledStudentsList.newOnly.length})</span>
                    </button>
                  )}
                </div>
              </div>
            </div>
          )}
        </div>
      )}

      {/* =================================================================== */}
      {/* TAB 2: STUDENT SCORES FROM SEPARATE SHEET #2 + AUTO-JOIN WITH #1    */}
      {/* =================================================================== */}
      {activeTab === 'scores-source' && (
        <div className="space-y-5">
          <SourcePickerPanel
            title="ប្រភពទី ២ · ភ្ជាប់ Google Sheet ពិន្ទុសិស្ស (ឯកសារផ្សេង ឬសន្លឹកផ្សេង)"
            subtitle="បិទភ្ជាប់ Sheet ID តារាងពិន្ទុ → ចុច «បង្ហាញសន្លឹកទាំងអស់» → ជ្រើសរើសសន្លឹកពិន្ទុ និង Range ដើម្បីផ្គូផ្គងជាមួយសិស្សពីប្រភពទី ១។"
            sheetInput={scSheetInput}
            onSheetInputChange={setScSheetInput}
            sheetPlaceholder="បិទភ្ជាប់ Sheet ID ឬ URL នៃតារាងពិន្ទុសិស្ស..."
            quickShortcuts={[
              ...(stuSheetInput.trim()
                ? [
                    {
                      label: 'ប្រើ Sheet ដូចប្រភពទី ១ (ប្តូរតែសន្លឹក)',
                      onClick: () => {
                        setScSheetInput(stuSheetInput);
                        if (stuMeta) {
                          setScMeta(stuMeta);
                          setScTab(stuMeta.tabs[0]?.title || '');
                        } else {
                          void loadScoreTabs(stuSheetInput);
                        }
                      },
                    },
                  ]
                : []),
              {
                label: 'ប្រើឯកសារសាលាបច្ចុប្បន្ន',
                onClick: () => {
                  setScSheetInput(currentSpreadsheet.spreadsheetId);
                  setScMeta(currentSpreadsheet);
                  setScTab(currentSpreadsheet.tabs[0]?.title || '');
                },
              },
            ]}
            meta={scMeta}
            selectedTab={scTab}
            onSelectTab={setScTab}
            rangeInput={scRange}
            onRangeInputChange={setScRange}
            rangePlaceholder="ទុកទំនេរ = អានគ្រប់មុខវិជ្ជាទាំងអស់ (ឬឧ. A1:AF500)"
            firstRowIsHeader={scFirstHeader}
            onFirstRowIsHeaderChange={(checked) => {
              setScFirstHeader(checked);
              saveDualConfig({ scoreFirstRowHeader: checked });
            }}
            resolvedRange={scResolvedRange}
            isLoadingTabs={scTabsLoading}
            isLoadingData={scLoading}
            error={scError}
            onLoadTabs={() => void loadScoreTabs()}
            onReadRange={(tab, rng) => void loadScoreRange(tab, rng)}
            onReauthorizeSheets={async () => {
              const newTok = await onReauthorizeSheets();
              if (newTok) {
                await loadScoreTabs(undefined, newTok);
              }
            }}
            readButtonLabel="ទាញពិន្ទុសិស្ស"
            rawPreviewColumns={scParsed.columns}
            rawPreviewRows={scParsed.dataRows}
          />

          {scParsed.dataRows.length > 0 && (
            <div className="print-container bg-white border border-slate-200 rounded-xl p-6 space-y-5">
              {/* Mapping + Exam metadata */}
              <div className="no-print space-y-4 pb-4 border-b border-slate-200">
                <h4 className="text-sm font-bold text-slate-900">
                  ផ្គូផ្គងជួរឈរពិន្ទុ (សន្លឹក «{scTab}») និងកំណត់វដ្តតេស្តស្តង់ដា
                </h4>
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                  {SCORE_FIELDS.map((f) => (
                    <div key={f.key} className="p-3 border border-slate-200 rounded-lg bg-slate-50/50">
                      <label className="block text-xs font-semibold text-slate-800 mb-1">
                        {f.labelKm}
                        {f.required && <span className="text-rose-600 ml-1">*</span>}
                      </label>
                      <select
                        value={scColMap[f.key] ?? ''}
                        onChange={(e) =>
                          setScColMap((prev) => ({ ...prev, [f.key]: e.target.value }))
                        }
                        className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white"
                      >
                        <option value="">-- មិនប្រើ --</option>
                        {scParsed.columns.map((c) => (
                          <option key={c.index} value={String(c.index)}>
                            [{c.colLetter}] {c.label}
                          </option>
                        ))}
                      </select>
                    </div>
                  ))}
                </div>

                <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3 pt-2">
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">
                      ពិន្ទុអតិបរមា (គណនា A–F)
                    </label>
                    <input
                      type="number"
                      min={1}
                      value={scMaxScore}
                      onChange={(e) => setScMaxScore(Math.max(1, Number(e.target.value) || 100))}
                      className="w-full px-2.5 py-1.5 text-xs font-mono border border-slate-300 rounded bg-white"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">
                      វដ្តតេស្ត
                    </label>
                    <select
                      value={scTestCycle}
                      onChange={(e) => setScTestCycle(e.target.value)}
                      className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white"
                    >
                      <option value="តេស្តវិនិច្ឆ័យដើមឆ្នាំ">តេស្តវិនិច្ឆ័យដើមឆ្នាំ</option>
                      <option value="តេស្តប្រចាំខែ">តេស្តប្រចាំខែ</option>
                      <option value="តេស្តប្រចាំត្រីមាស">តេស្តប្រចាំត្រីមាស</option>
                      <option value="តេស្តឆមាសទី១">តេស្តឆមាសទី១</option>
                      <option value="តេស្តឆមាសទី២ / ចុងឆ្នាំ">តេស្តឆមាសទី២ / ចុងឆ្នាំ</option>
                    </select>
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">
                      ខែ/ត្រីមាស
                    </label>
                    <input
                      type="text"
                      value={scMonthPeriod}
                      onChange={(e) => setScMonthPeriod(e.target.value)}
                      className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">
                      មុខវិជ្ជាលំនាំដើម
                    </label>
                    <input
                      type="text"
                      value={scSubjectDefault}
                      onChange={(e) => setScSubjectDefault(e.target.value)}
                      className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white"
                    />
                  </div>
                  <div>
                    <label className="block text-[11px] font-medium text-slate-600 mb-1">
                      ថ្នាក់លំនាំដើម (បើគ្មាន)
                    </label>
                    <input
                      type="text"
                      value={scDefaultClass}
                      onChange={(e) => setScDefaultClass(e.target.value)}
                      placeholder="ឧ. ៩A"
                      className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white"
                    />
                  </div>
                </div>
              </div>

              {/* Joined KPI Summary */}
              <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
                <div className="bg-slate-50 border border-slate-200 rounded-lg p-3.5">
                  <p className="text-xs text-slate-600">សិស្សមានពិន្ទុសរុប</p>
                  <p className="text-xl font-bold font-mono tabular-nums text-slate-900 mt-1">
                    {joinedScoresAnalysis.totalValid} នាក់
                  </p>
                </div>
                <div className="bg-blue-50/70 border border-blue-200 rounded-lg p-3.5">
                  <p className="text-xs text-blue-900 inline-flex items-center gap-1">
                    <Link2 className="w-3.5 h-3.5" />
                    <span>ផ្គូផ្គងជាមួយ Sheet សិស្ស</span>
                  </p>
                  <p className="text-xl font-bold font-mono tabular-nums text-blue-950 mt-1">
                    {joinedScoresAnalysis.matchedCount} / {joinedScoresAnalysis.records.length}
                  </p>
                </div>
                <div className="bg-emerald-50/70 border border-emerald-200 rounded-lg p-3.5">
                  <p className="text-xs text-emerald-800">និទ្ទេស ABC (ជាប់ស្តង់ដា)</p>
                  <p className="text-xl font-bold font-mono tabular-nums text-emerald-900 mt-1">
                    {joinedScoresAnalysis.totalAbc} ({joinedScoresAnalysis.abcPct}%)
                  </p>
                </div>
                <div className="bg-amber-50/70 border border-amber-200 rounded-lg p-3.5">
                  <p className="text-xs text-amber-900">និទ្ទេស DEF (ត្រូវបំប៉ន)</p>
                  <p className="text-xl font-bold font-mono tabular-nums text-amber-900 mt-1">
                    {joinedScoresAnalysis.totalDef} ({joinedScoresAnalysis.defPct}%)
                  </p>
                </div>
              </div>

              {/* Per-Class Summary Table ready for P1_Standard_Tests */}
              {joinedScoresAnalysis.classSummaries.length > 0 && (
                <div className="space-y-2">
                  <h5 className="text-xs font-bold text-slate-800">
                    សង្ខេបលទ្ធផលពិន្ទុ ABC / DEF តាមថ្នាក់ (ត្រៀមរក្សាទុកចូលសៀវភៅ ន-០១ តេស្តស្តង់ដា)
                  </h5>
                  <div className="overflow-x-auto border border-slate-200 rounded-lg">
                    <table className="w-full text-xs text-left border-collapse">
                      <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200">
                        <tr>
                          <th className="px-3 py-2">ថ្នាក់</th>
                          <th className="px-3 py-2">មុខវិជ្ជា</th>
                          <th className="px-3 py-2 text-right">សរុប</th>
                          <th className="px-3 py-2 text-right">A</th>
                          <th className="px-3 py-2 text-right">B</th>
                          <th className="px-3 py-2 text-right">C</th>
                          <th className="px-3 py-2 text-right">ABC (%)</th>
                          <th className="px-3 py-2 text-right">DEF</th>
                          <th className="px-3 py-2">សិស្សរៀនយឺត (E &amp; F)</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-200">
                        {joinedScoresAnalysis.classSummaries.map((g, i) => {
                          const abc = g.A + g.B + g.C;
                          const def = g.D + g.E + g.F;
                          const pct = g.total > 0 ? Math.round((abc / g.total) * 1000) / 10 : 0;
                          return (
                            <tr key={i}>
                              <td className="px-3 py-2 font-semibold text-slate-900">
                                {g.gradeClass}
                              </td>
                              <td className="px-3 py-2">{g.subject}</td>
                              <td className="px-3 py-2 text-right font-mono tabular-nums">
                                {g.total}
                              </td>
                              <td className="px-3 py-2 text-right font-mono tabular-nums">{g.A}</td>
                              <td className="px-3 py-2 text-right font-mono tabular-nums">{g.B}</td>
                              <td className="px-3 py-2 text-right font-mono tabular-nums">{g.C}</td>
                              <td className="px-3 py-2 text-right font-mono tabular-nums font-bold text-emerald-800">
                                {abc} ({pct}%)
                              </td>
                              <td className="px-3 py-2 text-right font-mono tabular-nums font-semibold text-amber-800">
                                {def}
                              </td>
                              <td className="px-3 py-2 text-slate-600 max-w-[260px] truncate">
                                {g.efNames.length > 0 ? g.efNames.join(', ') : '—'}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {/* FULL 1:1 Mirror of ALL Source 2 Rows & ALL Columns */}
              <div className="space-y-3">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h5 className="text-xs font-bold text-slate-900">
                      តារាងពិន្ទុពេញលេញដូចប្រភពទី ២ (
                      <span className="font-mono text-blue-700">{joinedScoresAnalysis.records.length}</span> ជួរដេក ·{' '}
                      <span className="font-mono text-emerald-700">{scParsed.columns.length}</span> ជួរឈរ)
                    </h5>
                    <p className="text-[11px] text-slate-500 mt-0.5">
                      បង្ហាញគ្រប់ជួរដេក និងគ្រប់ជួរឈរទាំងអស់ដូចគ្នា ១០០% នឹងឯកសារប្រភពទី ២
                    </p>
                  </div>

                  <div className="flex flex-wrap items-center gap-2">
                    <div className="relative">
                      <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
                      <input
                        type="text"
                        value={scSearch}
                        onChange={(e) => setScSearch(e.target.value)}
                        placeholder="ស្វែងរកក្នុងប្រភពទី ២..."
                        className="pl-8 pr-3 py-1.5 text-xs border border-slate-300 rounded-lg bg-white w-48 focus:outline-none focus:ring-2 focus:ring-blue-700/20"
                      />
                    </div>
                    <div className="inline-flex items-center p-0.5 bg-slate-100 rounded-lg text-xs">
                      <button
                        type="button"
                        onClick={() => setScTableViewMode('full')}
                        className={`px-2.5 py-1 rounded-md cursor-pointer ${
                          scTableViewMode === 'full'
                            ? 'bg-white text-slate-900 font-semibold shadow-2xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        គ្រប់ជួរឈរ ({scParsed.columns.length})
                      </button>
                      <button
                        type="button"
                        onClick={() => setScTableViewMode('compact')}
                        className={`px-2.5 py-1 rounded-md cursor-pointer ${
                          scTableViewMode === 'compact'
                            ? 'bg-white text-slate-900 font-semibold shadow-2xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        សង្ខេបផ្គូផ្គង
                      </button>
                    </div>
                  </div>
                </div>

                {(() => {
                  const q = scSearch.trim().toLowerCase();
                  const visibleScoreRows = q
                    ? joinedScoresAnalysis.records.filter((r) => {
                        const rawVals = r.rawCells ? Object.values(r.rawCells).join(' ') : '';
                        return `${r.studentId} ${r.studentName} ${r.gradeClass} ${r.grade} ${rawVals}`
                          .toLowerCase()
                          .includes(q);
                      })
                    : joinedScoresAnalysis.records;

                  if (scTableViewMode === 'full' && scParsed.columns.length > 0) {
                    return (
                      <div className="overflow-auto max-h-[540px] border border-slate-200 rounded-lg">
                        <table className="w-full text-xs text-left border-collapse">
                          <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200 sticky top-0 z-10">
                            <tr>
                              <th className="px-2.5 py-2 font-mono text-slate-400 bg-slate-50 whitespace-nowrap border-r border-slate-200">
                                ជួរ
                              </th>
                              {scParsed.columns.map((col) => (
                                <th key={col.index} className="px-3 py-2 whitespace-nowrap bg-slate-50">
                                  <span className="font-mono text-[10px] text-blue-700 mr-1">
                                    [{col.colLetter}]
                                  </span>
                                  <span>{col.label}</span>
                                </th>
                              ))}
                              <th className="px-3 py-2 text-center whitespace-nowrap sticky right-0 bg-slate-50 border-l border-slate-200">
                                និទ្ទេស
                              </th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200 bg-white">
                            {visibleScoreRows.map((r, idx) => (
                              <tr key={`${r.rowNum}-${idx}`} className="hover:bg-blue-50/30">
                                <td className="px-2.5 py-2 font-mono tabular-nums text-slate-400 whitespace-nowrap border-r border-slate-100">
                                  {r.rowNum}
                                </td>
                                {scParsed.columns.map((col) => {
                                  const cellVal = r.rawCells?.[col.label] || '';
                                  return (
                                    <td
                                      key={col.index}
                                      className="px-3 py-2 text-slate-800 whitespace-nowrap max-w-[220px] truncate"
                                      title={cellVal}
                                    >
                                      {cellVal || '—'}
                                    </td>
                                  );
                                })}
                                <td className="px-3 py-2 text-center font-mono font-bold whitespace-nowrap sticky right-0 bg-white border-l border-slate-100">
                                  <span
                                    className={
                                      r.grade === 'A' || r.grade === 'B' || r.grade === 'C'
                                        ? 'text-emerald-700'
                                        : r.grade === 'D'
                                        ? 'text-amber-700'
                                        : r.grade
                                        ? 'text-rose-700'
                                        : 'text-slate-400'
                                    }
                                  >
                                    {r.grade || '—'}
                                  </span>
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    );
                  }

                  return (
                    <div className="overflow-auto max-h-[540px] border border-slate-200 rounded-lg">
                      <table className="w-full text-xs text-left border-collapse">
                        <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200 sticky top-0 z-10">
                          <tr>
                            <th className="px-2.5 py-2 font-mono text-slate-400 bg-slate-50">#</th>
                            <th className="px-3 py-2 bg-slate-50">អត្តលេខ</th>
                            <th className="px-3 py-2 bg-slate-50">ឈ្មោះសិស្ស</th>
                            <th className="px-3 py-2 bg-slate-50">ភេទ (ពី Sheet ១)</th>
                            <th className="px-3 py-2 bg-slate-50">ថ្នាក់</th>
                            <th className="px-3 py-2 text-right bg-slate-50">ពិន្ទុ</th>
                            <th className="px-3 py-2 text-center bg-slate-50">និទ្ទេស</th>
                            <th className="px-3 py-2 bg-slate-50">ទូរស័ព្ទអាណាព្យាបាល</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-200 bg-white">
                          {visibleScoreRows.map((r, idx) => (
                            <tr key={`${r.rowNum}-${idx}`} className="hover:bg-blue-50/30">
                              <td className="px-2.5 py-2 font-mono text-slate-400">{idx + 1}</td>
                              <td className="px-3 py-2 font-mono">{r.studentId || '—'}</td>
                              <td className="px-3 py-2 font-medium text-slate-900">{r.studentName}</td>
                              <td className="px-3 py-2">{r.gender}</td>
                              <td className="px-3 py-2">{r.gradeClass}</td>
                              <td className="px-3 py-2 text-right font-mono tabular-nums">
                                {r.rawScore || '—'}
                              </td>
                              <td className="px-3 py-2 text-center font-mono font-bold">
                                <span
                                  className={
                                    r.grade === 'A' || r.grade === 'B' || r.grade === 'C'
                                      ? 'text-emerald-700'
                                      : r.grade
                                      ? 'text-amber-700'
                                      : 'text-slate-400'
                                  }
                                >
                                  {r.grade || '—'}
                                </span>
                              </td>
                              <td className="px-3 py-2 font-mono text-slate-600">
                                {r.guardianPhone || '—'}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  );
                })()}
              </div>

              {/* Save / Excel / PDF Actions */}
              <div className="no-print pt-4 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3">
                <ExcelPdfToolbar
                  compact
                  onExportExcel={() => {
                    const today = new Date().toISOString().slice(0, 10);
                    const cols: AppendixExportColumn[] = [
                      { key: 'gradeClass', label: 'ថ្នាក់', width: 12, align: 'center' },
                      { key: 'subject', label: 'មុខវិជ្ជា', width: 18 },
                      { key: 'total', label: 'សិស្សសរុប', width: 12, align: 'right' },
                      { key: 'A', label: 'និទ្ទេស A', width: 10, align: 'right' },
                      { key: 'B', label: 'និទ្ទេស B', width: 10, align: 'right' },
                      { key: 'C', label: 'និទ្ទេស C', width: 10, align: 'right' },
                      { key: 'D', label: 'និទ្ទេស D', width: 10, align: 'right' },
                      { key: 'E', label: 'និទ្ទេស E', width: 10, align: 'right' },
                      { key: 'F', label: 'និទ្ទេស F', width: 10, align: 'right' },
                      { key: 'abcPct', label: 'ជាប់ ABC (%)', width: 14, align: 'right' },
                      { key: 'efNames', label: 'បញ្ជីសិស្សរៀនយឺត (E/F)', width: 34 },
                    ];
                    exportTableToAppendixExcel({
                      filename: `វិភាគពិន្ទុ_ABC_DEF_ឧបសម្ព័ន្ធ_ន០១_${today}.xlsx`,
                      sheetName: 'ABC_DEF_Analysis',
                      appendixCode: 'ឧបសម្ព័ន្ធ ន-០១ · តារាង ២.១–២.៣',
                      titleKm: 'តារាងវិភាគលទ្ធផលសិក្សាសិស្សតាមនិទ្ទេស A B C និង D E F',
                      subtitleKm: `មុខវិជ្ជា៖ ${scSubjectDefault} · ពិន្ទុពេញ៖ ${scMaxScore}`,
                      schoolTitle: currentSpreadsheet.title,
                      schoolProfile,
                      metaRows: [
                        { label: 'សិស្សមានពិន្ទុសរុប', value: `${joinedScoresAnalysis.totalValid} នាក់` },
                        { label: 'ជាប់និទ្ទេស ABC', value: `${joinedScoresAnalysis.totalAbc} នាក់ (${joinedScoresAnalysis.abcPct}%)` },
                        { label: 'និទ្ទេស DEF (ត្រូវបំប៉ន)', value: `${joinedScoresAnalysis.totalDef} នាក់ (${joinedScoresAnalysis.defPct}%)` },
                      ],
                      columns: cols,
                      rows: joinedScoresAnalysis.classSummaries.map((grp) => {
                        const abc = grp.A + grp.B + grp.C;
                        const pct = grp.total > 0 ? Math.round((abc / grp.total) * 1000) / 10 : 0;
                        return {
                          gradeClass: grp.gradeClass,
                          subject: grp.subject,
                          total: grp.total,
                          A: grp.A,
                          B: grp.B,
                          C: grp.C,
                          D: grp.D,
                          E: grp.E,
                          F: grp.F,
                          abcPct: `${pct}%`,
                          efNames: grp.efNames.join(', ') || '—',
                        };
                      }),
                    });
                  }}
                  onExportPdf={() => {
                    const summaryCols: AppendixExportColumn[] = [
                      { key: 'gradeClass', label: 'ថ្នាក់', width: 12, align: 'center' },
                      { key: 'subject', label: 'មុខវិជ្ជា', width: 18 },
                      { key: 'total', label: 'សរុប', width: 10, align: 'right' },
                      { key: 'A', label: 'A', width: 8, align: 'right' },
                      { key: 'B', label: 'B', width: 8, align: 'right' },
                      { key: 'C', label: 'C', width: 8, align: 'right' },
                      { key: 'D', label: 'D', width: 8, align: 'right' },
                      { key: 'E', label: 'E', width: 8, align: 'right' },
                      { key: 'F', label: 'F', width: 8, align: 'right' },
                      { key: 'abcPct', label: 'ABC (%)', width: 12, align: 'right' },
                      { key: 'efNames', label: 'សិស្សរៀនយឺត (E/F)', width: 32 },
                    ];
                    const studentCols: AppendixExportColumn[] = [
                      { key: 'studentId', label: 'អត្តលេខ', width: 14 },
                      { key: 'studentName', label: 'ឈ្មោះសិស្ស', width: 24 },
                      { key: 'gender', label: 'ភេទ', width: 10, align: 'center' },
                      { key: 'gradeClass', label: 'ថ្នាក់', width: 12, align: 'center' },
                      { key: 'subject', label: 'មុខវិជ្ជា', width: 16 },
                      { key: 'rawScore', label: 'ពិន្ទុ', width: 10, align: 'right' },
                      { key: 'grade', label: 'និទ្ទេស', width: 10, align: 'center' },
                      { key: 'guardianPhone', label: 'ទូរស័ព្ទអាណាព្យាបាល', width: 18 },
                    ];
                    exportOfficialAppendixPdf({
                      titleKm: 'តារាងវិភាគលទ្ធផលសិក្សាសិស្សតាមនិទ្ទេស A B C និង D E F',
                      subtitleKm: `មុខវិជ្ជា៖ ${scSubjectDefault} · ពិន្ទុពេញ៖ ${scMaxScore}`,
                      appendixCode: 'ឧបសម្ព័ន្ធ ន-០១ · តារាង ២.១–២.៣',
                      schoolTitle: currentSpreadsheet.title,
                      schoolProfile,
                      orientation: 'landscape',
                      kpis: [
                        { label: 'សិស្សមានពិន្ទុសរុប', value: `${joinedScoresAnalysis.totalValid} នាក់` },
                        { label: 'ជាប់ ABC', value: `${joinedScoresAnalysis.totalAbc} (${joinedScoresAnalysis.abcPct}%)` },
                        { label: 'និទ្ទេស DEF', value: `${joinedScoresAnalysis.totalDef} (${joinedScoresAnalysis.defPct}%)` },
                        { label: 'ផ្គូផ្គងព័ត៌មានសិស្ស', value: `${joinedScoresAnalysis.matchedCount} នាក់` },
                      ],
                      sections: [
                        {
                          heading: '១. សង្ខេបលទ្ធផល ABC / DEF តាមថ្នាក់រៀន',
                          kind: 'table',
                          columns: summaryCols,
                          rows: joinedScoresAnalysis.classSummaries.map((grp) => {
                            const abc = grp.A + grp.B + grp.C;
                            const pct = grp.total > 0 ? Math.round((abc / grp.total) * 1000) / 10 : 0;
                            return {
                              gradeClass: grp.gradeClass,
                              subject: grp.subject,
                              total: grp.total,
                              A: grp.A,
                              B: grp.B,
                              C: grp.C,
                              D: grp.D,
                              E: grp.E,
                              F: grp.F,
                              abcPct: `${pct}%`,
                              efNames: grp.efNames.join(', ') || '—',
                            };
                          }),
                        },
                        {
                          heading: `២. បញ្ជីពិន្ទុសិស្សលម្អិត (${joinedScoresAnalysis.records.length} នាក់)`,
                          kind: 'table',
                          columns: studentCols,
                          rows: joinedScoresAnalysis.records.map((r) => ({
                            studentId: r.studentId || '—',
                            studentName: r.studentName,
                            gender: r.gender,
                            gradeClass: r.gradeClass,
                            subject: r.subject,
                            rawScore: r.rawScore || '—',
                            grade: r.grade || '—',
                            guardianPhone: r.guardianPhone || '—',
                          })),
                        },
                      ],
                    });
                  }}
                />

                <div className="flex flex-wrap items-center gap-2.5">
                  <button
                    type="button"
                    onClick={() => setActiveTab('student-plans')}
                    className="px-4 py-2 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-xl inline-flex items-center gap-1.5 cursor-pointer transition-colors"
                  >
                    <Target className="w-3.5 h-3.5" />
                    <span>ចាប់ផ្តើមធ្វើផែនការសិស្ស ({studentPlanDrafts.length} នាក់)</span>
                    <ArrowRight className="w-3.5 h-3.5" />
                  </button>

                  {isManager && p1Book && (
                    <button
                      type="button"
                      disabled={!hasP1Tab || joinedScoresAnalysis.classSummaries.length === 0}
                      onClick={handleSaveScoresSummaryToP1}
                      className="px-4 py-2 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50 transition-colors"
                    >
                      <Download className="w-3.5 h-3.5" />
                      <span>
                        រក្សាទុកសង្ខេប ABC/DEF ({joinedScoresAnalysis.classSummaries.length} ថ្នាក់) ចូល ន-០១
                      </span>
                    </button>
                  )}
                </div>
              </div>
            </div>
          )}
        </div>
      )}

      {/* =================================================================== */}
      {/* TAB 3: SOURCE 3 (DEFAULT SHEET 1-bpvMyMzUbE8-ikXRJ5UeO0t_YJNsJDHml9zsH5AYeU) */}
      {/* =================================================================== */}
      {activeTab === 'book-source' && (
        <div className="space-y-5">
          <SourcePickerPanel
            title="ប្រភពទី ៣ · ទិន្នន័យពី Google Sheet ប្រភពទី ៣ (គ្រប់ជួរដេក និងគ្រប់ជួរឈរ)"
            subtitle={`ភ្ជាប់ស្វ័យប្រវត្តិទៅ Sheet ID: ${DEFAULT_SOURCE3_SHEET_ID} — បង្ហាញគ្រប់ជួរដេក និងជួរឈរទាំងអស់ ព្រមទាំងអាចនាំចេញ Excel/PDF ឬនាំចូលសៀវភៅអភិបាលកិច្ចទាំង ១២។`}
            sheetInput={bkSheetInput}
            onSheetInputChange={setBkSheetInput}
            sheetPlaceholder={DEFAULT_SOURCE3_SHEET_ID}
            quickShortcuts={[
              {
                label: 'ប្រើ Sheet ប្រភពទី ៣ (1-bpvMyM...)',
                onClick: () => {
                  setBkSheetInput(DEFAULT_SOURCE3_SHEET_ID);
                  setBkRange('');
                  void loadBookRange('', '', undefined, DEFAULT_SOURCE3_SHEET_ID);
                },
              },
              {
                label: 'ប្រើឯកសារសាលាបច្ចុប្បន្ន',
                onClick: () => {
                  setBkSheetInput(currentSpreadsheet.spreadsheetId);
                  setBkMeta(currentSpreadsheet);
                  setBkTab(currentSpreadsheet.tabs[0]?.title || '');
                  setBkRange('');
                },
              },
            ]}
            meta={bkMeta}
            selectedTab={bkTab}
            onSelectTab={setBkTab}
            rangeInput={bkRange}
            onRangeInputChange={setBkRange}
            rangePlaceholder="ទុកទំនេរដើម្បីអានគ្រប់ជួរដេក និងគ្រប់ជួរឈរ"
            firstRowIsHeader={bkFirstHeader}
            onFirstRowIsHeaderChange={setBkFirstHeader}
            resolvedRange={bkResolvedRange}
            isLoadingTabs={bkTabsLoading}
            isLoadingData={bkLoading}
            error={bkError}
            onLoadTabs={() => void loadBookTabs()}
            onReadRange={(tab, rng) => void loadBookRange(tab, rng)}
            onReauthorizeSheets={async () => {
              const newTok = await onReauthorizeSheets();
              if (newTok) {
                await loadBookRange(undefined, undefined, newTok);
              }
            }}
            readButtonLabel="អានទិន្នន័យប្រភពទី ៣"
            rawPreviewColumns={bkParsed.columns}
            rawPreviewRows={bkParsed.dataRows}
          />

          {/* Full 1:1 Source 3 Data Mirror Table + Search + Official Excel/PDF Export */}
          {bkParsed.dataRows.length > 0 && bkParsed.columns.length > 0 && (() => {
            const q = bkSearch.trim().toLowerCase();
            const visibleBkRows = q
              ? bkParsed.dataRows.filter((r) =>
                  r.cells.some((c) => (c || '').toLowerCase().includes(q))
                )
              : bkParsed.dataRows;

            const buildSource3ExportCols = (): AppendixExportColumn[] =>
              bkParsed.columns.map((col) => ({
                key: `c_${col.index}`,
                label: col.label,
                width: Math.max(12, Math.min(28, col.label.length + 6)),
              }));

            const buildSource3ExportRows = () =>
              visibleBkRows.map((r) => {
                const obj: Record<string, string> = {};
                bkParsed.columns.forEach((col) => {
                  obj[`c_${col.index}`] = (r.cells[col.index] || '').trim();
                });
                return obj;
              });

            return (
              <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
                <div className="flex flex-wrap items-center justify-between gap-3">
                  <div>
                    <h3 className="text-sm font-bold text-slate-900">
                      តារាងទិន្នន័យប្រភពទី ៣ ពេញលេញ ({bkMeta?.title || 'ប្រភពទី ៣'} · សន្លឹក {bkTab})
                    </h3>
                    <p className="text-xs text-slate-600 mt-0.5">
                      បង្ហាញគ្រប់ជួរដូចគ្នា ១០០% នឹងប្រភពទី ៣៖{' '}
                      <strong className="font-mono text-slate-900">{visibleBkRows.length}</strong> /{' '}
                      <strong className="font-mono text-slate-900">{bkParsed.dataRows.length}</strong> ជួរដេក ·{' '}
                      <strong className="font-mono text-blue-700">{bkParsed.columns.length}</strong> ជួរឈរ
                    </p>
                  </div>

                  <div className="flex flex-wrap items-center gap-2">
                    <div className="relative">
                      <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                      <input
                        type="text"
                        value={bkSearch}
                        onChange={(e) => setBkSearch(e.target.value)}
                        placeholder="ស្វែងរកក្នុងប្រភពទី ៣..."
                        className="pl-8 pr-3 py-1.5 text-xs bg-white border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-500/20 focus:border-blue-600 w-56"
                      />
                    </div>

                    <ExcelPdfToolbar
                      compact
                      onExportExcel={() => {
                        const today = new Date().toISOString().slice(0, 10);
                        exportTableToAppendixExcel({
                          filename: `ប្រភពទី៣_${(bkTab || 'Data').replace(/[^\w\u1780-\u17FF]+/g, '_')}_${today}.xlsx`,
                          sheetName: (bkTab || 'Source3').slice(0, 31),
                          appendixCode: 'ប្រភពទី ៣ · ទិន្នន័យពី Google Sheet',
                          titleKm: `${bkMeta?.title || 'ទិន្នន័យប្រភពទី ៣'} — សន្លឹក ${bkTab}`,
                          subtitleKm: `Sheet ID: ${bkMeta?.spreadsheetId || bkSheetInput} · ${visibleBkRows.length} ជួរដេក · ${bkParsed.columns.length} ជួរឈរ`,
                          schoolTitle: currentSpreadsheet.title,
                          schoolProfile,
                          columns: buildSource3ExportCols(),
                          rows: buildSource3ExportRows(),
                        });
                      }}
                      onExportPdf={() => {
                        const cols = buildSource3ExportCols();
                        const rows = buildSource3ExportRows();
                        const maxColsPerChunk = 10;
                        const sections: Array<{
                          heading: string;
                          kind: 'table';
                          columns: AppendixExportColumn[];
                          rows: Array<Record<string, string>>;
                        }> = [];
                        for (let i = 0; i < cols.length; i += maxColsPerChunk) {
                          const part = cols.slice(i, i + maxColsPerChunk);
                          const partNum = Math.floor(i / maxColsPerChunk) + 1;
                          const totalParts = Math.ceil(cols.length / maxColsPerChunk);
                          sections.push({
                            heading:
                              totalParts > 1
                                ? `ផ្នែកទី ${partNum}/${totalParts} (ជួរឈរ ${i + 1}–${Math.min(i + maxColsPerChunk, cols.length)})`
                                : `បញ្ជីទិន្នន័យប្រភពទី ៣ (${rows.length} ជួរដេក · ${cols.length} ជួរឈរ)`,
                            kind: 'table',
                            columns: part,
                            rows,
                          });
                        }
                        exportOfficialAppendixPdf({
                          titleKm: `${bkMeta?.title || 'ទិន្នន័យប្រភពទី ៣'} — សន្លឹក ${bkTab}`,
                          subtitleKm: `Sheet ID: ${bkMeta?.spreadsheetId || bkSheetInput}`,
                          appendixCode: 'ប្រភពទី ៣ · ទិន្នន័យពី Google Sheet',
                          schoolTitle: currentSpreadsheet.title,
                          schoolProfile,
                          orientation: 'landscape',
                          kpis: [
                            { label: 'ជួរដេកសរុប', value: `${rows.length} ជួរ` },
                            { label: 'ជួរឈរសរុប', value: `${cols.length} ជួរឈរ` },
                          ],
                          sections,
                        });
                      }}
                    />
                  </div>
                </div>

                <div className="overflow-auto max-h-[540px] border border-slate-200 rounded-xl">
                  <table className="w-full text-xs text-left border-collapse">
                    <thead className="bg-slate-50 text-slate-700 font-semibold border-b border-slate-200 sticky top-0 z-10">
                      <tr>
                        <th className="px-2.5 py-2.5 font-mono text-slate-400 bg-slate-50 border-r border-slate-200 whitespace-nowrap">
                          ជួរ
                        </th>
                        <th className="px-2.5 py-2.5 bg-blue-50/70 text-blue-900 border-r border-slate-200 whitespace-nowrap">
                          អត្តលេខ ៤ខ្ទង់
                        </th>
                        {bkParsed.columns.map((col) => (
                          <th key={col.index} className="px-3 py-2.5 whitespace-nowrap bg-slate-50">
                            <span className="font-mono text-[10px] text-blue-700 mr-1">
                              [{col.colLetter}]
                            </span>
                            <span>{col.label}</span>
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 bg-white">
                      {visibleBkRows.map((r) => {
                        const rawId3 = bkIdColIdx >= 0 ? (r.cells[bkIdColIdx] || '').trim() : '';
                        const id4 = normalize4DigitStudentId(rawId3);
                        const matchedS1 = id4 ? studentJoinLookup.byId4.has(id4) : false;
                        return (
                          <tr key={r.sheetRowNum} className="hover:bg-blue-50/30">
                            <td className="px-2.5 py-2 font-mono tabular-nums text-slate-400 border-r border-slate-100 whitespace-nowrap">
                              {r.sheetRowNum}
                            </td>
                            <td className="px-2.5 py-2 border-r border-slate-100 whitespace-nowrap">
                              {id4 ? (
                                <span
                                  className={`inline-flex items-center gap-1 px-1.5 py-0.5 font-mono font-bold rounded border text-[11px] ${
                                    matchedS1
                                      ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                                      : 'bg-slate-50 text-slate-700 border-slate-200'
                                  }`}
                                >
                                  <span>{id4}</span>
                                  {matchedS1 && <span>✓</span>}
                                </span>
                              ) : (
                                <span className="text-slate-400">—</span>
                              )}
                            </td>
                            {bkParsed.columns.map((col) => {
                              const val = (r.cells[col.index] || '').trim();
                              return (
                                <td
                                  key={col.index}
                                  className="px-3 py-2 text-slate-800 whitespace-nowrap max-w-[240px] truncate"
                                  title={val}
                                >
                                  {val || '—'}
                                </td>
                              );
                            })}
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            );
          })()}

          {bkParsed.dataRows.length > 0 && targetBook && (
            <div className="bg-white border border-slate-200 rounded-xl p-6 space-y-4">
              <div className="max-w-xl">
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  ជ្រើសរើសសៀវភៅអភិបាលកិច្ចគោលដៅ (សម្រាប់នាំចូលពីប្រភពទី ៣)
                </label>
                <select
                  value={targetBookId}
                  onChange={(e) => setTargetBookId(e.target.value)}
                  className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  {allowedBooks.map((b) => (
                    <option key={b.id} value={b.id}>
                      {b.code} · {b.titleKm} ({b.sheetName})
                    </option>
                  ))}
                </select>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                {targetBook.columns.map((col) => (
                  <div key={col.key} className="p-3 border border-slate-200 rounded-lg bg-slate-50/50">
                    <label className="block text-xs font-semibold text-slate-800 mb-1">
                      {col.labelKm}
                    </label>
                    <select
                      value={bkColMap[col.key] ?? ''}
                      onChange={(e) =>
                        setBkColMap((prev) => ({ ...prev, [col.key]: e.target.value }))
                      }
                      className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded bg-white"
                    >
                      <option value="">-- ទុកទំនេរ --</option>
                      {bkParsed.columns.map((c) => (
                        <option key={c.index} value={String(c.index)}>
                          [{c.colLetter}] {c.label}
                        </option>
                      ))}
                    </select>
                  </div>
                ))}
              </div>

              <div className="pt-4 border-t border-slate-200 flex items-center justify-between gap-3">
                <span className="text-xs text-slate-600">
                  ត្រៀមនាំចូល{' '}
                  <span className="font-mono font-bold text-blue-900">{bkMappedRows.length}</span>{' '}
                  កំណត់ត្រា
                </span>
                <button
                  type="button"
                  disabled={!hasTargetBookTab || bkMappedRows.length === 0}
                  onClick={() => onImportBookEntries(targetBook, bkMappedRows)}
                  className="px-4 py-2 text-xs font-semibold text-white bg-blue-900 hover:bg-blue-800 rounded-lg inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50"
                >
                  <RefreshCw className="w-3.5 h-3.5" />
                  <span>នាំចូល {bkMappedRows.length} កំណត់ត្រាចូល {targetBook.code}</span>
                </button>
              </div>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
