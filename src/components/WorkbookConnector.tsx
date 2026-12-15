import React, { useState } from 'react';
import {
  FilePlus2,
  Link2,
  Clock,
  ArrowRight,
  Loader2,
  AlertCircle,
  FileSpreadsheet,
  RefreshCw,
  ExternalLink,
} from 'lucide-react';
import { SavedWorkbookBookmark } from '../types/governance';
import { DiagnosedSheetsError, extractSpreadsheetId } from '../services/googleSheets';

interface WorkbookConnectorProps {
  userEmail: string;
  bookmarks: SavedWorkbookBookmark[];
  isBusy: boolean;
  errorMessage: string | null;
  diagnosedError?: DiagnosedSheetsError | null;
  onCreateNewWorkbook: (schoolWorkbookTitle: string) => void;
  onConnectExisting: (spreadsheetId: string) => Promise<void>;
  onReauthorizeSheets?: () => Promise<string | null>;
  onCancel?: () => void;
}

export const WorkbookConnector: React.FC<WorkbookConnectorProps> = ({
  userEmail,
  bookmarks,
  isBusy,
  errorMessage,
  diagnosedError,
  onCreateNewWorkbook,
  onConnectExisting,
  onReauthorizeSheets,
  onCancel,
}) => {
  const defaultYear = new Date().getFullYear();
  const [newTitle, setNewTitle] = useState(
    `ប្រព័ន្ធអភិបាលកិច្ចសាលារៀន — ឆ្នាំសិក្សា ${defaultYear}-${defaultYear + 1}`
  );
  const [sheetInput, setSheetInput] = useState('');
  const [inputError, setInputError] = useState<string | null>(null);
  const [isReauthing, setIsReauthing] = useState(false);

  const handleConnectSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setInputError(null);
    const id = extractSpreadsheetId(sheetInput);
    if (!id) {
      setInputError(
        'សូមបញ្ចូលតំណភ្ជាប់ Google Sheets ពេញលេញ (URL) ឬលេខសម្គាល់ Spreadsheet ID ឱ្យបានត្រឹមត្រូវ។'
      );
      return;
    }
    await onConnectExisting(id);
  };

  const handleCreateSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    const trimmed = newTitle.trim();
    if (!trimmed) return;
    onCreateNewWorkbook(trimmed);
  };

  return (
    <div className="max-w-5xl mx-auto px-6 py-10 lg:py-12 animate-ui-fade">
      <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4 mb-8">
        <div>
          <p className="text-xs font-semibold text-blue-700">
            ភ្ជាប់ឯកសារទិន្នន័យ · {userEmail}
          </p>
          <h1 className="text-2xl sm:text-3xl font-bold text-slate-950 mt-1.5 tracking-tight">
            ជ្រើសរើស ឬបង្កើត Google Sheet សម្រាប់សាលារៀន
          </h1>
          <p className="text-sm text-slate-600 mt-2 max-w-2xl leading-relaxed">
            ទិន្នន័យសិស្ស វត្តមានប្រចាំថ្ងៃ សៀវភៅអភិបាលកិច្ចទាំង ១២ ក្បាល និងរបាយការណ៍ប្រចាំថ្ងៃ
            នឹងត្រូវរក្សាទុកផ្ទាល់នៅក្នុងឯកសារ Google Sheet ដែលអ្នកភ្ជាប់។
          </p>
        </div>

        {onCancel && (
          <button
            type="button"
            onClick={onCancel}
            className="px-4 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-200 rounded-xl hover:bg-slate-50 transition-colors shrink-0 cursor-pointer"
          >
            ត្រឡប់ទៅផ្ទាំងការងារ
          </button>
        )}
      </div>

      {(diagnosedError || errorMessage) && (
        <div
          role="alert"
          className="mb-6 flex items-start gap-3 p-4 bg-rose-50/90 border border-rose-200 rounded-2xl text-sm text-rose-950"
        >
          <AlertCircle className="w-5 h-5 text-rose-600 shrink-0 mt-0.5" />
          <div className="space-y-2 flex-1 min-w-0">
            <p className="font-bold text-rose-950">
              {diagnosedError?.titleKm || 'មិនអាចភ្ជាប់ Google Sheet បានទេ'}
            </p>
            <p className="text-xs leading-relaxed text-rose-900">
              {diagnosedError?.detailKm || errorMessage}
            </p>
            {diagnosedError?.rawError && (
              <p className="text-[11px] font-mono text-rose-700/90 bg-rose-100/70 px-2.5 py-1 rounded-lg break-all">
                {diagnosedError.rawError}
              </p>
            )}
            <div className="flex flex-wrap items-center gap-2 pt-1">
              {onReauthorizeSheets && (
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
                  className="px-3.5 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50"
                >
                  {isReauthing ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                  ) : (
                    <RefreshCw className="w-3.5 h-3.5" />
                  )}
                  <span>ផ្តល់សិទ្ធិ Google Sheets / ប្តូរគណនីម្តងទៀត</span>
                </button>
              )}
              {extractSpreadsheetId(sheetInput) && (
                <a
                  href={`https://docs.google.com/spreadsheets/d/${extractSpreadsheetId(sheetInput)}/edit`}
                  target="_blank"
                  rel="noopener noreferrer"
                  className="px-3.5 py-1.5 text-xs font-medium text-rose-900 bg-white border border-rose-300 hover:bg-rose-50 rounded-xl inline-flex items-center gap-1.5"
                >
                  <ExternalLink className="w-3.5 h-3.5" />
                  <span>បើក Sheet នេះដើម្បីពិនិត្យ Share</span>
                </a>
              )}
            </div>
          </div>
        </div>
      )}

      <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 items-stretch">
        {/* Option 1: Create Complete 15-Tab Governance Workbook */}
        <form
          onSubmit={handleCreateSubmit}
          className="surface-card rounded-2xl p-7 flex flex-col justify-between"
        >
          <div>
            <div className="w-11 h-11 rounded-xl bg-blue-50 text-blue-700 flex items-center justify-center mb-5">
              <FilePlus2 className="w-5 h-5" />
            </div>
            <h2 className="text-lg font-bold text-slate-950">
              01. បង្កើតឯកសារ Google Sheet ថ្មីដោយស្វ័យប្រវត្តិ
            </h2>
            <p className="text-sm text-slate-600 mt-2 leading-relaxed">
              ប្រព័ន្ធនឹងបង្កើត Google Sheet ថ្មីមួយនៅក្នុងគណនី Google របស់អ្នក ដែលមានស្រាប់ ១៥
              Tabs (សិស្ស វត្តមាន របាយការណ៍ប្រចាំថ្ងៃ សៀវភៅនាយក ៦ និងសៀវភៅគ្រូ ៦) រួមជាមួយក្បាលតារាងជាភាសាខ្មែរ។
            </p>

            <div className="mt-5">
              <label
                htmlFor="new-workbook-title"
                className="block text-xs font-semibold text-slate-700 mb-1.5"
              >
                ឈ្មោះឯកសារ Google Sheet ថ្មី
              </label>
              <input
                id="new-workbook-title"
                type="text"
                value={newTitle}
                onChange={(e) => setNewTitle(e.target.value)}
                required
                className="w-full px-3.5 py-2.5 text-sm border border-slate-200 rounded-xl focus:outline-none focus:ring-2 focus:ring-blue-600/30 focus:border-blue-600 bg-slate-50/50 focus:bg-white transition-colors"
              />
            </div>
          </div>

          <div className="mt-6 pt-5 border-t border-slate-100">
            <button
              type="submit"
              disabled={isBusy || !newTitle.trim()}
              className="w-full px-4 py-2.5 text-sm font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-xl shadow-xs transition-colors flex items-center justify-center gap-2 disabled:opacity-60 cursor-pointer"
            >
              {isBusy ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <FileSpreadsheet className="w-4 h-4" />
              )}
              <span>បង្កើតឯកសារសាលារៀនថ្មី (១៥ Tabs)</span>
            </button>
          </div>
        </form>

        {/* Option 2: Connect Existing Google Sheet */}
        <form
          onSubmit={handleConnectSubmit}
          className="surface-card rounded-2xl p-7 flex flex-col justify-between"
        >
          <div>
            <div className="w-11 h-11 rounded-xl bg-emerald-50 text-emerald-700 flex items-center justify-center mb-5">
              <Link2 className="w-5 h-5" />
            </div>
            <h2 className="text-lg font-bold text-slate-950">
              02. ភ្ជាប់ឯកសារ Google Sheet ដែលមានស្រាប់
            </h2>
            <p className="text-sm text-slate-600 mt-2 leading-relaxed">
              ប្រសិនបើសាលារៀនអ្នកមាន Google Sheet រួចហើយ សូមចម្លង URL ឬ Spreadsheet ID
              មកដាក់ទីនេះ។ ប្រព័ន្ធនឹងអានឈ្មោះ Tab ជាក់ស្តែង និងអនុញ្ញាតឱ្យបន្ថែម Tab ដែលខ្វះដោយស្វ័យប្រវត្តិ។
            </p>

            <div className="mt-5">
              <label
                htmlFor="existing-sheet-url"
                className="block text-xs font-semibold text-slate-700 mb-1.5"
              >
                តំណភ្ជាប់ Google Sheets (URL) ឬ Spreadsheet ID
              </label>
              <input
                id="existing-sheet-url"
                type="text"
                value={sheetInput}
                onChange={(e) => {
                  setSheetInput(e.target.value);
                  setInputError(null);
                }}
                placeholder="https://docs.google.com/spreadsheets/d/..."
                className="w-full px-3.5 py-2.5 text-sm font-mono border border-slate-200 rounded-xl focus:outline-none focus:ring-2 focus:ring-blue-600/30 focus:border-blue-600 bg-slate-50/50 focus:bg-white transition-colors"
              />
              {inputError && <p className="mt-1.5 text-xs text-rose-700">{inputError}</p>}
            </div>
          </div>

          <div className="mt-6 pt-5 border-t border-slate-100">
            <button
              type="submit"
              disabled={isBusy || !sheetInput.trim()}
              className="w-full px-4 py-2.5 text-sm font-semibold text-white bg-[#0B1324] hover:bg-slate-800 rounded-xl transition-colors flex items-center justify-center gap-2 disabled:opacity-50 cursor-pointer"
            >
              {isBusy ? (
                <Loader2 className="w-4 h-4 animate-spin" />
              ) : (
                <ArrowRight className="w-4 h-4" />
              )}
              <span>ភ្ជាប់ទៅកាន់ឯកសារនេះ</span>
            </button>
          </div>
        </form>
      </div>

      {/* Recently Opened Workbooks */}
      {bookmarks.length > 0 && (
        <div className="mt-8 surface-card rounded-2xl overflow-hidden">
          <div className="px-6 py-4 border-b border-slate-100 flex items-center gap-2">
            <Clock className="w-4 h-4 text-slate-400" />
            <h3 className="text-sm font-bold text-slate-900">
              ឯកសារ Google Sheet ដែលបានភ្ជាប់ថ្មីៗ
            </h3>
          </div>
          <div className="divide-y divide-slate-100">
            {bookmarks.map((bm) => (
              <div
                key={bm.spreadsheetId}
                className="px-6 py-3.5 flex items-center justify-between gap-4 hover:bg-slate-50/80 transition-colors"
              >
                <div className="min-w-0">
                  <p className="text-sm font-semibold text-slate-900 truncate">{bm.title}</p>
                  <p className="text-xs text-slate-400 font-mono truncate mt-0.5">
                    {bm.spreadsheetId}
                  </p>
                </div>
                <button
                  type="button"
                  disabled={isBusy}
                  onClick={() => onConnectExisting(bm.spreadsheetId)}
                  className="px-3.5 py-1.5 text-xs font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 rounded-xl transition-colors shrink-0 cursor-pointer disabled:opacity-50"
                >
                  បើកឯកសារ
                </button>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
};
