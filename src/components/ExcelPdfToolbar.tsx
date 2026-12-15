import React, { useRef, useState } from 'react';
import { FileSpreadsheet, Upload, FileText, FileDown, Loader2 } from 'lucide-react';

interface ExcelPdfToolbarProps {
  onExportExcel: () => void;
  onExportPdf: () => void;
  onDownloadTemplate?: () => void;
  onImportExcel?: (file: File) => Promise<string | void> | string | void;
  excelLabel?: string;
  pdfLabel?: string;
  importLabel?: string;
  templateLabel?: string;
  compact?: boolean;
}

export const ExcelPdfToolbar: React.FC<ExcelPdfToolbarProps> = ({
  onExportExcel,
  onExportPdf,
  onDownloadTemplate,
  onImportExcel,
  excelLabel = 'នាំចេញ Excel',
  pdfLabel = 'នាំចេញ PDF',
  importLabel = 'នាំចូល Excel',
  templateLabel = 'គំរូ Excel',
  compact = false,
}) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [isImporting, setIsImporting] = useState(false);
  const [feedback, setFeedback] = useState<{ type: 'ok' | 'err'; text: string } | null>(null);

  const btnSize = compact
    ? 'px-2.5 py-1.5 text-xs gap-1.5'
    : 'px-3 py-2 text-xs font-medium gap-1.5';

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file || !onImportExcel) return;
    setFeedback(null);
    setIsImporting(true);
    try {
      const msg = await onImportExcel(file);
      if (typeof msg === 'string' && msg) {
        setFeedback({ type: 'ok', text: msg });
        setTimeout(() => setFeedback(null), 5000);
      }
    } catch (err) {
      const text = err instanceof Error ? err.message : 'មិនអាចអានឯកសារ Excel នេះបានទេ។';
      setFeedback({ type: 'err', text });
    } finally {
      setIsImporting(false);
    }
  };

  return (
    <div className="no-print flex flex-wrap items-center gap-1.5">
      {onImportExcel && (
        <>
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={handleFileChange}
            className="hidden"
          />
          <button
            type="button"
            disabled={isImporting}
            onClick={() => fileInputRef.current?.click()}
            className={`${btnSize} font-medium text-slate-700 bg-white border border-slate-200/90 hover:border-blue-300 hover:bg-blue-50/50 hover:text-blue-900 rounded-xl transition-all inline-flex items-center whitespace-nowrap cursor-pointer disabled:opacity-50 shadow-2xs`}
          >
            {isImporting ? (
              <Loader2 className="w-3.5 h-3.5 text-blue-700 animate-spin" />
            ) : (
              <Upload className="w-3.5 h-3.5 text-blue-700" />
            )}
            <span>{importLabel}</span>
          </button>
        </>
      )}

      {onDownloadTemplate && (
        <button
          type="button"
          onClick={onDownloadTemplate}
          className={`${btnSize} font-medium text-slate-600 bg-white border border-slate-200/90 hover:border-slate-300 hover:bg-slate-50 hover:text-slate-900 rounded-xl transition-all inline-flex items-center whitespace-nowrap cursor-pointer shadow-2xs`}
        >
          <FileDown className="w-3.5 h-3.5 text-slate-400" />
          <span>{templateLabel}</span>
        </button>
      )}

      <button
        type="button"
        onClick={onExportExcel}
        className={`${btnSize} font-medium text-slate-700 bg-white border border-slate-200/90 hover:border-emerald-300 hover:bg-emerald-50/50 hover:text-emerald-900 rounded-xl transition-all inline-flex items-center whitespace-nowrap cursor-pointer shadow-2xs`}
      >
        <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600" />
        <span>{excelLabel}</span>
      </button>

      <button
        type="button"
        onClick={onExportPdf}
        className={`${btnSize} font-medium text-slate-700 bg-white border border-slate-200/90 hover:border-rose-300 hover:bg-rose-50/50 hover:text-rose-900 rounded-xl transition-all inline-flex items-center whitespace-nowrap cursor-pointer shadow-2xs`}
      >
        <FileText className="w-3.5 h-3.5 text-rose-600" />
        <span>{pdfLabel}</span>
      </button>

      {feedback && (
        <span
          className={`text-xs px-2.5 py-1 rounded-xl border ${
            feedback.type === 'ok'
              ? 'bg-emerald-50 text-emerald-900 border-emerald-200'
              : 'bg-rose-50 text-rose-900 border-rose-200'
          }`}
        >
          {feedback.text}
        </span>
      )}
    </div>
  );
};
