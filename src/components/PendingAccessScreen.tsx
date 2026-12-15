import React, { useState } from 'react';
import {
  Clock,
  ShieldAlert,
  RefreshCw,
  LogOut,
  CheckCircle2,
  Save,
  UserCircle2,
} from 'lucide-react';
import { PortalMode, SchoolUserAccount } from '../types/governance';

interface PendingAccessScreenProps {
  account: SchoolUserAccount;
  isBusy: boolean;
  onRecheckStatus: () => Promise<void>;
  onUpdateProfile: (updates: {
    displayName: string;
    requestedRole: PortalMode;
    assignedClass: string;
    subject: string;
    phone: string;
  }) => Promise<void>;
  onSignOut: () => Promise<void>;
}

export const PendingAccessScreen: React.FC<PendingAccessScreenProps> = ({
  account,
  isBusy,
  onRecheckStatus,
  onUpdateProfile,
  onSignOut,
}) => {
  const [displayName, setDisplayName] = useState(account.displayName);
  const [requestedRole, setRequestedRole] = useState<PortalMode>(account.requestedRole);
  const [assignedClass, setAssignedClass] = useState(account.assignedClass);
  const [subject, setSubject] = useState(account.subject);
  const [phone, setPhone] = useState(account.phone);
  const [isSaving, setIsSaving] = useState(false);
  const [savedNotice, setSavedNotice] = useState(false);

  const isSuspended = account.status === 'suspended';

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (isSuspended) return;
    setIsSaving(true);
    setSavedNotice(false);
    try {
      await onUpdateProfile({
        displayName: displayName.trim() || account.displayName,
        requestedRole,
        assignedClass: assignedClass.trim(),
        subject: subject.trim(),
        phone: phone.trim(),
      });
      setSavedNotice(true);
    } finally {
      setIsSaving(false);
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col">
      <header className="bg-white border-b border-slate-200 px-6 h-16 flex items-center justify-between">
        <span className="text-base font-bold text-slate-900">ប្រព័ន្ធអភិបាលកិច្ចសាលារៀន</span>
        <div className="flex items-center gap-3">
          <span className="text-xs text-slate-600 hidden sm:inline">{account.email}</span>
          <button
            type="button"
            onClick={onSignOut}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg cursor-pointer"
          >
            <LogOut className="w-3.5 h-3.5" />
            <span>ចាកចេញ</span>
          </button>
        </div>
      </header>

      <main className="flex-1 flex items-center justify-center p-6">
        <div className="max-w-xl w-full bg-white border border-slate-200 rounded-xl p-7 space-y-6">
          <div className="flex items-start gap-4">
            <div
              className={`w-12 h-12 rounded-xl flex items-center justify-center shrink-0 ${
                isSuspended ? 'bg-red-50 text-red-700' : 'bg-amber-50 text-amber-700'
              }`}
            >
              {isSuspended ? <ShieldAlert className="w-6 h-6" /> : <Clock className="w-6 h-6" />}
            </div>
            <div>
              <h1 className="text-xl font-bold text-slate-900">
                {isSuspended
                  ? 'គណនីរបស់អ្នកត្រូវបានផ្អាកការប្រើប្រាស់'
                  : 'គណនីកំពុងរង់ចាំការអនុម័តពីនាយកសាលា'}
              </h1>
              <p className="mt-1.5 text-sm text-slate-600 leading-relaxed">
                {isSuspended
                  ? 'គណៈគ្រប់គ្រងសាលារៀនបានផ្អាកសិទ្ធិចូលប្រើប្រាស់សម្រាប់គណនីនេះជាបណ្ដោះអាសន្ន។ សូមទាក់ទងនាយកសាលា ឬអ្នកគ្រប់គ្រងប្រព័ន្ធ។'
                  : 'អ្នកបានចូលគណនី Google ដោយជោគជ័យ ប៉ុន្តែត្រូវរង់ចាំនាយកសាលាអនុម័តតួនាទី (គណៈគ្រប់គ្រង ឬ គ្រូបង្រៀន) ជាមុនសិន។'}
              </p>
            </div>
          </div>

          <div className="p-4 bg-slate-50 border border-slate-200 rounded-lg flex items-center gap-3">
            <UserCircle2 className="w-5 h-5 text-slate-500 shrink-0" />
            <div className="min-w-0 text-xs">
              <p className="font-semibold text-slate-900 truncate">{account.displayName}</p>
              <p className="text-slate-600 truncate">{account.email}</p>
            </div>
          </div>

          {!isSuspended && (
            <form onSubmit={handleSubmit} className="space-y-4 pt-2 border-t border-slate-200">
              <p className="text-xs font-semibold text-slate-800">
                បំពេញព័ត៌មានសម្គាល់ខ្លួន ដើម្បីឱ្យនាយកសាលាងាយស្រួលអនុម័ត៖
              </p>

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    ឈ្មោះពេញ
                  </label>
                  <input
                    type="text"
                    required
                    maxLength={120}
                    value={displayName}
                    onChange={(e) => setDisplayName(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
                  />
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    តួនាទីដែលស្នើសុំ
                  </label>
                  <select
                    value={requestedRole}
                    onChange={(e) => setRequestedRole(e.target.value as PortalMode)}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
                  >
                    <option value="teacher">គ្រូបង្រៀន</option>
                    <option value="principal">នាយកសាលា / គណៈគ្រប់គ្រង</option>
                  </select>
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    ថ្នាក់ទទួលបន្ទុក (បើមាន)
                  </label>
                  <input
                    type="text"
                    maxLength={60}
                    placeholder="ឧ. 12A ឬ 9B"
                    value={assignedClass}
                    onChange={(e) => setAssignedClass(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
                  />
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    មុខវិជ្ជា / ផ្នែកទទួលបន្ទុក
                  </label>
                  <input
                    type="text"
                    maxLength={80}
                    placeholder="ឧ. គណិតវិទ្យា ឬ រដ្ឋបាល"
                    value={subject}
                    onChange={(e) => setSubject(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
                  />
                </div>

                <div className="sm:col-span-2">
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    លេខទូរសព្ទទំនាក់ទំនង
                  </label>
                  <input
                    type="text"
                    maxLength={30}
                    placeholder="ឧ. 012 345 678"
                    value={phone}
                    onChange={(e) => setPhone(e.target.value)}
                    className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-900/20 focus:border-blue-900"
                  />
                </div>
              </div>

              {savedNotice && (
                <div className="flex items-center gap-2 text-xs text-emerald-800 bg-emerald-50 border border-emerald-200 px-3 py-2 rounded-lg">
                  <CheckCircle2 className="w-4 h-4 shrink-0" />
                  <span>បានរក្សាទុកព័ត៌មានសំណើរបស់អ្នករួចរាល់។</span>
                </div>
              )}

              <div className="flex flex-wrap items-center justify-between gap-3 pt-2">
                <button
                  type="submit"
                  disabled={isSaving}
                  className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold text-white bg-blue-900 hover:bg-blue-800 rounded-lg disabled:opacity-60 cursor-pointer"
                >
                  <Save className="w-3.5 h-3.5" />
                  <span>{isSaving ? 'កំពុងរក្សាទុក...' : 'រក្សាទុកព័ត៌មានសំណើ'}</span>
                </button>

                <button
                  type="button"
                  onClick={onRecheckStatus}
                  disabled={isBusy}
                  className="inline-flex items-center gap-2 px-4 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg disabled:opacity-60 cursor-pointer"
                >
                  <RefreshCw className={`w-3.5 h-3.5 ${isBusy ? 'animate-spin' : ''}`} />
                  <span>ពិនិត្យស្ថានភាពអនុម័តម្តងទៀត</span>
                </button>
              </div>
            </form>
          )}
        </div>
      </main>
    </div>
  );
};
