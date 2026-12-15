import React, { useState } from 'react';
import {
  BookOpen,
  FileSpreadsheet,
  ShieldCheck,
  AlertCircle,
  Briefcase,
  Users,
  CheckCircle2,
  UserCheck,
  ArrowRight,
} from 'lucide-react';
import { DEFAULT_GOVERNANCE_BOOKS } from '../data/governanceBooks';
import { PortalMode } from '../types/governance';
import schoolCampusHeroImg from '../assets/images/school_campus_hero_1797304638393.jpg';

interface SignedOutLandingProps {
  selectedPortal: PortalMode;
  onSelectPortal: (mode: PortalMode) => void;
  onSignIn: (portalMode: PortalMode) => Promise<void>;
  isSigningIn: boolean;
  notice: string | null;
}

const PRINCIPAL_BOOKS = DEFAULT_GOVERNANCE_BOOKS.filter((b) => b.role === 'principal');
const TEACHER_BOOKS = DEFAULT_GOVERNANCE_BOOKS.filter((b) => b.role === 'teacher');

export const SignedOutLanding: React.FC<SignedOutLandingProps> = ({
  selectedPortal,
  onSelectPortal,
  onSignIn,
  isSigningIn,
  notice,
}) => {
  const [imgFailed, setImgFailed] = useState(false);
  const [showBlueprint, setShowBlueprint] = useState(false);

  return (
    <div className="min-h-screen bg-[#F6F8FB] bg-mineral-grid text-slate-900 flex flex-col">
      {/* Clean 3-Zone Top Bar */}
      <header className="sticky top-0 z-20 bg-white/85 backdrop-blur-md border-b border-slate-200/80">
        <div className="max-w-7xl mx-auto px-6 h-16 flex items-center justify-between gap-8">
          <a
            href="#top"
            className="flex items-center gap-2.5 text-base font-bold tracking-tight text-slate-950 whitespace-nowrap shrink-0"
          >
            <span className="w-8 h-8 rounded-xl bg-[#0B1324] text-white flex items-center justify-center shrink-0">
              <svg viewBox="0 0 24 24" className="w-4 h-4" fill="none" stroke="currentColor" strokeWidth="2.1">
                <path d="M4 19.5v-15A2.5 2.5 0 0 1 6.5 2H20v20H6.5a2.5 2.5 0 0 1 0-5H20" />
                <path d="M9 7h7M9 11h5" />
              </svg>
            </span>
            <span>អភិបាលកិច្ចសាលារៀន</span>
          </a>

          <nav className="hidden md:flex items-center gap-7 text-sm font-medium text-slate-600">
            <button
              type="button"
              onClick={() => onSelectPortal('principal')}
              className={`hover:text-slate-950 transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                selectedPortal === 'principal' ? 'text-slate-950 font-semibold' : ''
              }`}
            >
              គណៈគ្រប់គ្រង
            </button>
            <button
              type="button"
              onClick={() => onSelectPortal('teacher')}
              className={`hover:text-slate-950 transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                selectedPortal === 'teacher' ? 'text-slate-950 font-semibold' : ''
              }`}
            >
              គ្រូបង្រៀន
            </button>
            <button
              type="button"
              onClick={() => setShowBlueprint((prev) => !prev)}
              className="hover:text-slate-950 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              សៀវភៅទាំង ១២
            </button>
          </nav>

          <div className="flex items-center shrink-0">
            <button
              type="button"
              onClick={() => onSignIn(selectedPortal)}
              disabled={isSigningIn}
              className="px-4 py-2 text-xs font-semibold text-white bg-[#0B1324] hover:bg-blue-800 rounded-xl transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
            >
              ចូលប្រព័ន្ធ
            </button>
          </div>
        </div>
      </header>

      <main id="top" className="flex-1 flex flex-col justify-center">
        <section className="max-w-6xl w-full mx-auto px-6 py-10 lg:py-14">
          <div className="grid grid-cols-1 lg:grid-cols-12 gap-7 items-stretch">
            {/* Left: Modern Elevated Login Portal */}
            <div className="lg:col-span-6 surface-card rounded-2xl p-7 lg:p-9 flex flex-col justify-between animate-ui-fade">
              <div>
                <p className="text-xs font-semibold text-blue-700 tracking-wide">
                  ក្រសួងអប់រំ យុវជន និងកីឡា · ប្រព័ន្ធអភិបាលកិច្ច ២០២៦
                </p>
                <h1 className="mt-2.5 text-2xl sm:text-3xl font-bold text-slate-950 leading-tight tracking-tight">
                  ចូលប្រើប្រាស់ប្រព័ន្ធអភិបាលកិច្ចសាលារៀន
                </h1>
                <p className="mt-2.5 text-sm text-slate-600 leading-relaxed">
                  ជ្រើសរើសតួនាទីរបស់អ្នក រួចផ្ទៀងផ្ទាត់ដោយគណនី Google ដើម្បីគ្រប់គ្រងសៀវភៅទាំង ១២
                  ឧបសម្ព័ន្ធ វត្តមាន និងទិន្នន័យសិស្សផ្ទាល់លើ Google Sheets។
                </p>

                {/* Role Portal Selector */}
                <div className="mt-6">
                  <p className="text-xs font-semibold text-slate-700 mb-2.5">
                    ជ្រើសរើសច្រកចូលតាមតួនាទី៖
                  </p>
                  <div className="grid grid-cols-2 gap-3">
                    <button
                      type="button"
                      onClick={() => onSelectPortal('principal')}
                      className={`p-4 rounded-xl border text-left transition-all cursor-pointer ${
                        selectedPortal === 'principal'
                          ? 'bg-[#0B1324] border-[#0B1324] text-white shadow-sm'
                          : 'bg-slate-50/80 border-slate-200/90 text-slate-800 hover:bg-white hover:border-slate-300'
                      }`}
                    >
                      <div className="flex items-center gap-2">
                        <Briefcase className="w-4 h-4 shrink-0" />
                        <span className="text-sm font-bold">គណៈគ្រប់គ្រង / នាយក</span>
                      </div>
                      <p
                        className={`mt-1.5 text-xs leading-relaxed ${
                          selectedPortal === 'principal' ? 'text-slate-300' : 'text-slate-500'
                        }`}
                      >
                        គ្រប់គ្រងសៀវភៅទាំង ១២ និងសិទ្ធិគ្រូ
                      </p>
                    </button>

                    <button
                      type="button"
                      onClick={() => onSelectPortal('teacher')}
                      className={`p-4 rounded-xl border text-left transition-all cursor-pointer ${
                        selectedPortal === 'teacher'
                          ? 'bg-emerald-800 border-emerald-800 text-white shadow-sm'
                          : 'bg-slate-50/80 border-slate-200/90 text-slate-800 hover:bg-white hover:border-slate-300'
                      }`}
                    >
                      <div className="flex items-center gap-2">
                        <BookOpen className="w-4 h-4 shrink-0" />
                        <span className="text-sm font-bold">គ្រូបង្រៀន</span>
                      </div>
                      <p
                        className={`mt-1.5 text-xs leading-relaxed ${
                          selectedPortal === 'teacher' ? 'text-emerald-100' : 'text-slate-500'
                        }`}
                      >
                        សៀវភៅគ្រូ ៦ ក្បាល សិស្ស និងវត្តមាន
                      </p>
                    </button>
                  </div>
                </div>

                {/* Role Capabilities (Clean Hairline List, No Nested Card Clutter) */}
                <div className="mt-6 pt-5 border-t border-slate-100 space-y-2.5">
                  <p className="text-xs font-semibold text-slate-800">
                    {selectedPortal === 'principal'
                      ? 'សិទ្ធិច្រកចូល គណៈគ្រប់គ្រង / នាយកសាលា'
                      : 'សិទ្ធិច្រកចូល គ្រូបន្ទុកថ្នាក់ / គ្រូមុខវិជ្ជា'}
                  </p>
                  <ul className="space-y-2 text-xs text-slate-600">
                    {selectedPortal === 'principal' ? (
                      <>
                        <li className="flex items-center gap-2.5">
                          <CheckCircle2 className="w-4 h-4 text-blue-700 shrink-0" />
                          <span>គ្រប់គ្រងសៀវភៅនាយក ៦ ក្បាល (ន-០១ – ន-០៦) និងសៀវភៅគ្រូ ៦ ក្បាល</span>
                        </li>
                        <li className="flex items-center gap-2.5">
                          <CheckCircle2 className="w-4 h-4 text-blue-700 shrink-0" />
                          <span>អនុម័តគណនីគ្រូបង្រៀន នាំចេញ/នាំចូល Excel និង PDF តាមឧបសម្ព័ន្ធ</span>
                        </li>
                        <li className="flex items-center gap-2.5">
                          <CheckCircle2 className="w-4 h-4 text-blue-700 shrink-0" />
                          <span>ភ្ជាប់ Google Sheets រួមរបស់សាលា និងទាញពិន្ទុ/សិស្សពី Sheet ID</span>
                        </li>
                      </>
                    ) : (
                      <>
                        <li className="flex items-center gap-2.5">
                          <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                          <span>ប្រើប្រាស់សៀវភៅអភិបាលកិច្ចគ្រូបង្រៀនទាំង ៦ ក្បាល (គ-០១ – គ-០៦)</span>
                        </li>
                        <li className="flex items-center gap-2.5">
                          <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                          <span>កត់ត្រាទិន្នន័យសិស្ស ស្រង់វត្តមានប្រចាំថ្ងៃ និងនាំចេញ Excel / PDF</span>
                        </li>
                        <li className="flex items-center gap-2.5">
                          <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                          <span>ភ្ជាប់ទិន្នន័យសាលាដោយស្វ័យប្រវត្តិក្រោយទទួលការអនុម័តពីនាយកសាលា</span>
                        </li>
                      </>
                    )}
                  </ul>
                </div>

                {notice && (
                  <div
                    role="alert"
                    className="mt-5 flex items-start gap-3 p-3.5 bg-rose-50 border border-rose-200 rounded-xl text-xs text-rose-900 leading-relaxed"
                  >
                    <AlertCircle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
                    <span>{notice}</span>
                  </div>
                )}

                {/* Official Google Sign-In Action */}
                <div className="mt-6">
                  <button
                    type="button"
                    onClick={() => onSignIn(selectedPortal)}
                    disabled={isSigningIn}
                    className="gsi-material-button w-full justify-center"
                  >
                    <div className="gsi-material-button-state" />
                    <div className="gsi-material-button-content-wrapper">
                      <div className="gsi-material-button-icon">
                        <svg
                          version="1.1"
                          xmlns="http://www.w3.org/2000/svg"
                          viewBox="0 0 48 48"
                          style={{ display: 'block' }}
                        >
                          <path
                            fill="#EA4335"
                            d="M24 9.5c3.54 0 6.71 1.22 9.21 3.6l6.85-6.85C35.9 2.38 30.47 0 24 0 14.62 0 6.51 5.38 2.56 13.22l7.98 6.19C12.43 13.72 17.74 9.5 24 9.5z"
                          />
                          <path
                            fill="#4285F4"
                            d="M46.98 24.55c0-1.57-.15-3.09-.38-4.55H24v9.02h12.94c-.58 2.96-2.26 5.48-4.78 7.18l7.73 6c4.51-4.18 7.09-10.36 7.09-17.65z"
                          />
                          <path
                            fill="#FBBC05"
                            d="M10.53 28.59c-.48-1.45-.76-2.99-.76-4.59s.27-3.14.76-4.59l-7.98-6.19C.92 16.46 0 20.12 0 24c0 3.88.92 7.54 2.56 10.78l7.97-6.19z"
                          />
                          <path
                            fill="#34A853"
                            d="M24 48c6.48 0 11.93-2.13 15.89-5.81l-7.73-6c-2.15 1.45-4.92 2.3-8.16 2.3-6.26 0-11.57-4.22-13.47-9.91l-7.98 6.19C6.51 42.62 14.62 48 24 48z"
                          />
                          <path fill="none" d="M0 0h48v48H0z" />
                        </svg>
                      </div>
                      <span className="gsi-material-button-contents">
                        {isSigningIn
                          ? 'កំពុងផ្ទៀងផ្ទាត់គណនី និងសិទ្ធិ...'
                          : selectedPortal === 'principal'
                          ? 'ចូលប្រព័ន្ធដោយគណនី Google (នាយក / គណៈគ្រប់គ្រង)'
                          : 'ចូលប្រព័ន្ធដោយគណនី Google (គ្រូបង្រៀន)'}
                      </span>
                    </div>
                  </button>
                </div>
              </div>

              <div className="mt-6 pt-5 border-t border-slate-100 flex items-start gap-2.5 text-xs text-slate-500">
                <UserCheck className="w-4 h-4 text-blue-700 shrink-0 mt-0.5" />
                <span>
                  គណនីដែលបានអនុញ្ញាតជាមុននឹងចូលប្រើភ្លាមៗ។ គណនីថ្មីនឹងផ្ញើសំណើជូននាយកសាលាដើម្បីអនុម័តសិទ្ធិ។
                </span>
              </div>
            </div>

            {/* Right: Modern Editorial Campus Visual & Quantitative Proof */}
            <div className="lg:col-span-6 relative rounded-2xl overflow-hidden border border-slate-200/80 bg-[#0B1324] min-h-[420px] flex flex-col justify-end shadow-sm animate-ui-fade">
              {!imgFailed ? (
                <img
                  src={schoolCampusHeroImg}
                  alt="បរិវេណវិទ្យាល័យកម្ពុជាប្រកបដោយភាពស្អាតបាត និងសណ្តាប់ធ្នាប់"
                  referrerPolicy="no-referrer"
                  onError={() => setImgFailed(true)}
                  className="absolute inset-0 w-full h-full object-cover"
                />
              ) : (
                <div className="absolute inset-0 bg-gradient-to-br from-[#0B1324] via-blue-950 to-slate-900 flex flex-col items-center justify-center p-10 text-center text-white">
                  <FileSpreadsheet className="w-12 h-12 text-blue-300 mb-4" />
                  <p className="text-lg font-semibold">ប្រព័ន្ធគ្រប់គ្រងអភិបាលកិច្ចសាលារៀន</p>
                </div>
              )}

              <div className="relative z-10 bg-gradient-to-t from-[#070D1A]/95 via-[#070D1A]/75 to-transparent p-7 lg:p-8 text-white space-y-5">
                <div>
                  <p className="text-xs font-medium text-blue-200">
                    ស្តង់ដាសាលារៀនគំរូ ២០២៦ · ក្រសួងអប់រំ យុវជន និងកីឡា
                  </p>
                  <h2 className="mt-1.5 text-xl sm:text-2xl font-bold leading-snug tracking-tight">
                    ប្រព័ន្ធគ្រប់គ្រងសៀវភៅអភិបាលកិច្ចទាំង ១២ ក្បាល និងឧបសម្ព័ន្ធឌីជីថល
                  </h2>
                </div>

                <div className="grid grid-cols-3 gap-4 pt-4 border-t border-white/15">
                  <div>
                    <p className="text-xl font-bold font-mono tabular-nums text-white">៦ ក្បាល</p>
                    <p className="text-xs text-slate-300 mt-0.5">សៀវភៅនាយក (ន-០១–០៦)</p>
                  </div>
                  <div>
                    <p className="text-xl font-bold font-mono tabular-nums text-white">៦ ក្បាល</p>
                    <p className="text-xs text-slate-300 mt-0.5">សៀវភៅគ្រូ (គ-០១–០៦)</p>
                  </div>
                  <div>
                    <p className="text-xl font-bold font-mono tabular-nums text-white">Excel · PDF</p>
                    <p className="text-xs text-slate-300 mt-0.5">គំរូឧបសម្ព័ន្ធផ្លូវការ</p>
                  </div>
                </div>

                <button
                  type="button"
                  onClick={() => setShowBlueprint((prev) => !prev)}
                  className="inline-flex items-center gap-1.5 text-xs font-medium text-blue-200 hover:text-white transition-colors cursor-pointer"
                >
                  <span>
                    {showBlueprint ? 'លាក់រចនាសម្ព័ន្ធសៀវភៅទាំង ១២' : 'ពិនិត្យរចនាសម្ព័ន្ធសៀវភៅទាំង ១២'}
                  </span>
                  <ArrowRight className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          </div>

          {/* Expandable 12-Book MoEYS 2026 System Blueprint */}
          {showBlueprint && (
            <div className="mt-8 surface-card rounded-2xl p-6 lg:p-8 animate-ui-fade">
              <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-4 pb-5 border-b border-slate-100">
                <div>
                  <p className="text-xs font-semibold text-blue-700">
                    ស្តង់ដាសេចក្តីណែនាំប្រតិបត្តិ ២០២៦ · ក្រសួងអប់រំ យុវជន និងកីឡា
                  </p>
                  <h2 className="text-lg font-bold text-slate-950 mt-1">
                    រចនាសម្ព័ន្ធប្រព័ន្ធពេញលេញ ១៥ Tabs (សៀវភៅទាំង ១២ + ទិន្នន័យសិស្ស ៣)
                  </h2>
                </div>
                <div className="flex items-center gap-2 text-xs text-slate-500 font-mono">
                  <Users className="w-4 h-4 text-blue-700 shrink-0" />
                  <span>Students · Daily_Attendance · Daily_Reports</span>
                </div>
              </div>

              <div className="mt-6 grid grid-cols-1 lg:grid-cols-2 gap-6">
                <div className="rounded-xl border border-slate-200/80 overflow-hidden">
                  <div className="px-4 py-3 bg-slate-50/80 border-b border-slate-200/80 flex items-center gap-2">
                    <Briefcase className="w-4 h-4 text-blue-700" />
                    <h3 className="text-sm font-bold text-slate-900">
                      ៦ សៀវភៅគណៈគ្រប់គ្រង / នាយកសាលា (ន-០១ – ន-០៦)
                    </h3>
                  </div>
                  <ul className="divide-y divide-slate-100 text-xs">
                    {PRINCIPAL_BOOKS.map((book) => (
                      <li key={book.id} className="px-4 py-3 flex items-start justify-between gap-3">
                        <div className="min-w-0">
                          <p className="font-semibold text-slate-900 leading-snug">{book.titleKm}</p>
                          <p className="text-slate-500 mt-0.5 line-clamp-1">{book.descriptionKm}</p>
                        </div>
                        <span className="font-mono text-blue-700 font-semibold shrink-0">
                          {book.code}
                        </span>
                      </li>
                    ))}
                  </ul>
                </div>

                <div className="rounded-xl border border-slate-200/80 overflow-hidden">
                  <div className="px-4 py-3 bg-slate-50/80 border-b border-slate-200/80 flex items-center gap-2">
                    <BookOpen className="w-4 h-4 text-emerald-700" />
                    <h3 className="text-sm font-bold text-slate-900">
                      ៦ សៀវភៅគ្រូបង្រៀន (គ-០១ – គ-០៦)
                    </h3>
                  </div>
                  <ul className="divide-y divide-slate-100 text-xs">
                    {TEACHER_BOOKS.map((book) => (
                      <li key={book.id} className="px-4 py-3 flex items-start justify-between gap-3">
                        <div className="min-w-0">
                          <p className="font-semibold text-slate-900 leading-snug">{book.titleKm}</p>
                          <p className="text-slate-500 mt-0.5 line-clamp-1">{book.descriptionKm}</p>
                        </div>
                        <span className="font-mono text-emerald-700 font-semibold shrink-0">
                          {book.code}
                        </span>
                      </li>
                    ))}
                  </ul>
                </div>
              </div>
            </div>
          )}
        </section>
      </main>

      <footer className="bg-white/80 border-t border-slate-200/80">
        <div className="max-w-7xl mx-auto px-6 py-4 flex flex-col sm:flex-row items-center justify-between gap-2 text-xs text-slate-500">
          <div className="flex items-center gap-2">
            <ShieldCheck className="w-4 h-4 text-slate-400" />
            <span>ផ្ទៀងផ្ទាត់ដោយ Google · Firebase RBAC · Google Sheets</span>
          </div>
          <span>ប្រព័ន្ធគ្រប់គ្រងអភិបាលកិច្ចសាលារៀន</span>
        </div>
      </footer>
    </div>
  );
};
