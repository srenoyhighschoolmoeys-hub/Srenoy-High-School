import React, { useState } from 'react';
import { AlertTriangle, FileSpreadsheet, Loader2, X } from 'lucide-react';
import { ConfirmActionRequest } from '../types/governance';

interface ConfirmSheetActionModalProps {
  request: ConfirmActionRequest | null;
  onClose: () => void;
}

export const ConfirmSheetActionModal: React.FC<ConfirmSheetActionModalProps> = ({
  request,
  onClose,
}) => {
  const [isExecuting, setIsExecuting] = useState(false);

  if (!request) return null;

  const handleConfirm = async () => {
    setIsExecuting(true);
    try {
      await request.onConfirm();
      onClose();
    } catch {
      // Error surfaced by parent toast/banner; close modal so user sees feedback
      onClose();
    } finally {
      setIsExecuting(false);
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/50 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="confirm-sheet-modal-title"
    >
      <div className="bg-white border border-slate-200 rounded-xl shadow-xl max-w-lg w-full overflow-hidden">
        <div className="px-6 py-5 border-b border-slate-200 flex items-start justify-between gap-4">
          <div className="flex items-start gap-3">
            <div
              className={`w-10 h-10 rounded-lg flex items-center justify-center shrink-0 ${
                request.isDestructive
                  ? 'bg-red-50 text-red-700'
                  : 'bg-blue-50 text-blue-900'
              }`}
            >
              {request.isDestructive ? (
                <AlertTriangle className="w-5 h-5" />
              ) : (
                <FileSpreadsheet className="w-5 h-5" />
              )}
            </div>
            <div>
              <h3
                id="confirm-sheet-modal-title"
                className="text-base font-semibold text-slate-900"
              >
                {request.title}
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                បញ្ជាក់មុនពេលធ្វើបច្ចុប្បន្នភាពលើ Google Sheets
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            disabled={isExecuting}
            aria-label="បិទ"
            className="text-slate-400 hover:text-slate-700 p-1 rounded-md transition-colors cursor-pointer"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="px-6 py-5 space-y-4">
          <p className="text-sm text-slate-700 leading-relaxed">{request.description}</p>

          <dl className="bg-slate-50 border border-slate-200 rounded-lg p-4 space-y-2 text-xs">
            <div className="flex items-center justify-between gap-4">
              <dt className="text-slate-500">ឯកសារ Google Sheet</dt>
              <dd className="font-medium text-slate-900 text-right truncate max-w-[260px]">
                {request.spreadsheetTitle}
              </dd>
            </div>
            <div className="flex items-center justify-between gap-4">
              <dt className="text-slate-500">ផ្ទាំងទិន្នន័យ (Tab)</dt>
              <dd className="font-mono font-medium text-slate-900 text-right">
                {request.sheetName}
              </dd>
            </div>
            <div className="flex items-center justify-between gap-4">
              <dt className="text-slate-500">សកម្មភាព</dt>
              <dd className="font-medium text-slate-900 text-right">{request.actionSummary}</dd>
            </div>
            {typeof request.affectedCount === 'number' && (
              <div className="flex items-center justify-between gap-4">
                <dt className="text-slate-500">ចំនួនជួរដេក/ធាតុដែលប៉ះពាល់</dt>
                <dd className="font-mono font-semibold tabular-nums text-slate-900">
                  {request.affectedCount}
                </dd>
              </div>
            )}
          </dl>
        </div>

        <div className="px-6 py-4 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-3">
          <button
            type="button"
            onClick={onClose}
            disabled={isExecuting}
            className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors cursor-pointer disabled:opacity-50"
          >
            បោះបង់
          </button>
          <button
            type="button"
            onClick={handleConfirm}
            disabled={isExecuting}
            className={`px-4 py-2 text-sm font-medium text-white rounded-lg transition-colors flex items-center gap-2 cursor-pointer disabled:opacity-60 ${
              request.isDestructive
                ? 'bg-red-700 hover:bg-red-800'
                : 'bg-blue-900 hover:bg-blue-800'
            }`}
          >
            {isExecuting && <Loader2 className="w-4 h-4 animate-spin" />}
            <span>
              {isExecuting
                ? 'កំពុងដំណើរការ...'
                : request.confirmLabel || (request.isDestructive ? 'បញ្ជាក់ការលុប' : 'បញ្ជាក់ និងរក្សាទុក')}
            </span>
          </button>
        </div>
      </div>
    </div>
  );
};
