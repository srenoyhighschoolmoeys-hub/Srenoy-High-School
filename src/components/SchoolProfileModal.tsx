import React, { useEffect, useState } from 'react';
import { Building2, X } from 'lucide-react';
import { SchoolProfile } from '../types/governance';

interface SchoolProfileModalProps {
  isOpen: boolean;
  profile: SchoolProfile;
  onSave: (updated: SchoolProfile) => void;
  onClose: () => void;
}

export const SchoolProfileModal: React.FC<SchoolProfileModalProps> = ({
  isOpen,
  profile,
  onSave,
  onClose,
}) => {
  const [form, setForm] = useState<SchoolProfile>(profile);

  useEffect(() => {
    setForm(profile);
  }, [profile, isOpen]);

  if (!isOpen) return null;

  const handleSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    onSave({
      schoolName: form.schoolName.trim() || profile.schoolName,
      province: form.province.trim(),
      district: form.district.trim(),
      academicYear: form.academicYear.trim(),
      principalName: form.principalName.trim(),
      smcChairName: form.smcChairName.trim(),
    });
    onClose();
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/50 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="school-profile-modal-title"
    >
      <div className="bg-white border border-slate-200 rounded-xl shadow-xl max-w-xl w-full overflow-hidden">
        <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between">
          <div className="flex items-center gap-2.5">
            <div className="w-8 h-8 rounded-lg bg-blue-50 text-blue-900 flex items-center justify-center">
              <Building2 className="w-4 h-4" />
            </div>
            <div>
              <h3 id="school-profile-modal-title" className="text-base font-semibold text-slate-900">
                ព័ត៌មានសាលារៀន និងក្បាលរបាយការណ៍ផ្លូវការ
              </h3>
              <p className="text-xs text-slate-500">
                ប្រើដោយស្វ័យប្រវត្តិលើរបាយការណ៍ប្រចាំថ្ងៃ និងរបាយការណ៍ផ្នែកទី៣ ទាំង ១២ សៀវភៅ
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="បិទ"
            className="text-slate-400 hover:text-slate-700 p-1 cursor-pointer"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <form onSubmit={handleSubmit} className="p-6 space-y-4">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <div className="sm:col-span-2">
              <label className="block text-xs font-medium text-slate-700 mb-1">
                ឈ្មោះសាលារៀនផ្លូវការ *
              </label>
              <input
                type="text"
                required
                value={form.schoolName}
                onChange={(e) => setForm({ ...form, schoolName: e.target.value })}
                placeholder="ឧ. វិទ្យាល័យស្រែណូយ"
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                មន្ទីរអប់រំ យុវជន និងកីឡា ខេត្ត/រាជធានី
              </label>
              <input
                type="text"
                value={form.province}
                onChange={(e) => setForm({ ...form, province: e.target.value })}
                placeholder="ឧ. ខេត្តសៀមរាប"
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                ឆ្នាំសិក្សា
              </label>
              <input
                type="text"
                value={form.academicYear}
                onChange={(e) => setForm({ ...form, academicYear: e.target.value })}
                placeholder="ឧ. ២០២៥-២០២៦"
                className="w-full px-3 py-2 text-sm font-mono border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>

            <div className="sm:col-span-2">
              <label className="block text-xs font-medium text-slate-700 mb-1">
                ការិយាល័យអប់រំ យុវជន និងកីឡា ក្រុង/ស្រុក/ខណ្ឌ
              </label>
              <input
                type="text"
                value={form.district}
                onChange={(e) => setForm({ ...form, district: e.target.value })}
                placeholder="ឧ. ការិយាល័យអប់រំ យុវជន និងកីឡា ស្រុកវ៉ារិន"
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                ឈ្មោះនាយកសាលា
              </label>
              <input
                type="text"
                value={form.principalName}
                onChange={(e) => setForm({ ...form, principalName: e.target.value })}
                placeholder="គោត្តនាម-នាម នាយកសាលា"
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                ឈ្មោះប្រធាន គគស
              </label>
              <input
                type="text"
                value={form.smcChairName}
                onChange={(e) => setForm({ ...form, smcChairName: e.target.value })}
                placeholder="គោត្តនាម-នាម ប្រធាន គគស"
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>
          </div>

          <div className="pt-4 border-t border-slate-200 flex items-center justify-end gap-3">
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg cursor-pointer"
            >
              បោះបង់
            </button>
            <button
              type="submit"
              className="px-4 py-2 text-sm font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg cursor-pointer"
            >
              រក្សាទុកព័ត៌មានសាលា
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
