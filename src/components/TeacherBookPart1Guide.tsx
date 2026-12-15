import React, { useMemo, useState } from 'react';
import {
  BookOpen,
  ExternalLink,
  Printer,
  CheckCircle2,
  ClipboardList,
  Save,
  ArrowRight,
} from 'lucide-react';
import { GovernanceBookConfig, StudentRecord } from '../types/governance';

interface TeacherBookPart1GuideProps {
  book: GovernanceBookConfig;
  schoolTitle: string;
  students: StudentRecord[];
  tabExists: boolean;
  onQuickLogEntry?: (values: Record<string, string>) => void;
  onOpenAppendix?: (appendixCode: string) => void;
  onOpenPart3?: () => void;
}

const WEEK_DAYS = ['ចន្ទ', 'អង្គារ', 'ពុធ', 'ព្រហស្បតិ៍', 'សុក្រ', 'សៅរ៍', 'អាទិត្យ'];

const TIME_SLOTS: Array<{ id: string; period: string; label: string }> = [
  { id: 'm1', period: 'ព្រឹក', label: '០៥:០០ – ០៧:០០' },
  { id: 'm2', period: 'ព្រឹក', label: '០៧:០០ – ១១:០០' },
  { id: 'a1', period: 'រសៀល', label: '១១:០០ – ០១:០០' },
  { id: 'a2', period: 'រសៀល', label: '០១:០០ – ០៥:០០' },
  { id: 'e1', period: 'យប់', label: '០៥:០០ – ០៧:០០' },
  { id: 'e2', period: 'យប់', label: '០៧:០០ – ០៩:០០' },
];

const ACTIVITY_CODE_OPTIONS = [
  { value: '', label: '—' },
  { value: '១', label: '១ - ស្វ័យសិក្សា App/សន្លឹកកិច្ចការ' },
  { value: '២', label: '២ - រៀនជាមួយគ្រូនៅសាលា' },
  { value: '៣', label: '៣ - ក្លឹបសិក្សានៅសាលា' },
  { value: '៤', label: '៤ - ក្លឹបសិក្សានៅផ្ទះ' },
  { value: '៥', label: '៥ - គម្រោង៖ ប្រធានបទ/សំណើ' },
  { value: '៦', label: '៦ - គម្រោង៖ ទិន្នន័យកុំព្យូទ័រ/ទូរស័ព្ទ' },
  { value: '៧', label: '៧ - គម្រោង៖ បណ្ណាល័យ/សម្ភាសន៍' },
  { value: '៨', label: '៨ - គម្រោង៖ ផលិតផល/កសិដ្ឋាន' },
  { value: '៩', label: '៩ - ជួយផ្ទះ៖ សម្អាតផ្ទះ' },
  { value: '១០', label: '១០ - ជួយផ្ទះ៖ ដាំបាយ/មើលប្អូន' },
  { value: '១១', label: '១១ - ជួយផ្ទះ៖ ដងទឹក/បោកគក់' },
  { value: '១២', label: '១២ - ជួយផ្ទះ៖ លក់ដូរ/ដាំដុះ/ចំណូល' },
];

export const TeacherBookPart1Guide: React.FC<TeacherBookPart1GuideProps> = ({
  book,
  schoolTitle,
  students,
  tabExists,
  onQuickLogEntry,
  onOpenAppendix,
  onOpenPart3,
}) => {
  const guide = book.moeysGuide;

  // Interactive Book 1 Appendix 1.1 & 1.2 Builder State
  const [selectedStudentId, setSelectedStudentId] = useState('');
  const [studentName, setStudentName] = useState('');
  const [gender, setGender] = useState<'ប្រុស' | 'ស្រី'>('ប្រុស');
  const [gradeClass, setGradeClass] = useState('');
  const [homeroomTeacher, setHomeroomTeacher] = useState('');
  const [pathway, setPathway] = useState('គន្លងវិទ្យាសាស្ត្រ');
  const [parentSigned, setParentSigned] = useState('មាន (✓)');
  const [cctSigned, setCctSigned] = useState('មាន (✓)');
  const [scheduleGrid, setScheduleGrid] = useState<Record<string, string>>({});

  // Interactive Principal Book 2 Appendix 1.3.គ Model School 5-Standard Calculator
  const [schoolLevel, setSchoolLevel] = useState<'secondary' | 'primary'>('secondary');
  const [evalPeriod, setEvalPeriod] = useState('ត្រីមាសទី២');
  const [stdScores, setStdScores] = useState<Record<string, string>>({
    s1: '',
    s2: '',
    s3: '',
    s4: '',
    s5: '',
  });

  const modelSchoolStandards = useMemo(
    () => [
      {
        key: 's1',
        code: 'ស្តង់ដាទី ១',
        label: 'លទ្ធផលសិក្សារបស់សិស្ស',
        indicators: schoolLevel === 'secondary' ? '២១ សូចនាករ' : '២០ សូចនាករ',
        max: schoolLevel === 'secondary' ? 105 : 100,
      },
      {
        key: 's2',
        code: 'ស្តង់ដាទី ២',
        label: 'ដំណើរការបង្រៀន និងរៀន',
        indicators: '២៩ សូចនាករ',
        max: 145,
      },
      {
        key: 's3',
        code: 'ស្តង់ដាទី ៣',
        label: 'ការចូលរួមរបស់សហគមន៍',
        indicators: '៦ សូចនាករ',
        max: 30,
      },
      {
        key: 's4',
        code: 'ស្តង់ដាទី ៤',
        label: 'ដំណើរការប្រតិបត្តិការ និងរដ្ឋបាលសាលារៀន',
        indicators: '២៣ សូចនាករ',
        max: 115,
      },
      {
        key: 's5',
        code: 'ស្តង់ដាទី ៥',
        label: 'គណនេយ្យភាពរបស់សាលារៀន',
        indicators: '៤ សូចនាករ',
        max: 20,
      },
    ],
    [schoolLevel]
  );

  const modelSchoolTotals = useMemo(() => {
    const maxTotal = schoolLevel === 'secondary' ? 415 : 410;
    const passThreshold = schoolLevel === 'secondary' ? 249 : 246;
    const total = modelSchoolStandards.reduce((sum, st) => {
      const n = Number(stdScores[st.key] || 0);
      if (!Number.isFinite(n) || n < 0) return sum;
      return sum + Math.min(n, st.max);
    }, 0);
    const percent = maxTotal > 0 ? Math.round((total / maxTotal) * 1000) / 10 : 0;
    const hasAnyInput = Object.values(stdScores).some((v) => v.trim() !== '');
    return { total, maxTotal, passThreshold, percent, passed: total >= passThreshold, hasAnyInput };
  }, [modelSchoolStandards, schoolLevel, stdScores]);

  const activeStudents = useMemo(
    () => students.filter((s) => s.status === 'កំពុងសិក្សា'),
    [students]
  );

  // Group reference items cleanly by their group label
  const groupedReferences = useMemo(() => {
    if (!guide?.referenceItems || guide.referenceItems.length === 0) return [];
    const groups = new Map<string, typeof guide.referenceItems>();
    guide.referenceItems.forEach((item) => {
      const grp = item.group || 'ព័ត៌មានយោង';
      const arr = groups.get(grp) || [];
      arr.push(item);
      groups.set(grp, arr);
    });
    return Array.from(groups.entries());
  }, [guide]);

  if (!guide) return null;

  const handleSelectStudent = (id: string) => {
    setSelectedStudentId(id);
    const match = activeStudents.find((s) => s.studentId === id);
    if (match) {
      setStudentName(match.fullName);
      setGender(match.gender);
      setGradeClass(match.gradeClass);
    }
  };

  const handleCellChange = (slotId: string, dayIndex: number, code: string) => {
    const key = `${slotId}_${dayIndex}`;
    setScheduleGrid((prev) => ({ ...prev, [key]: code }));
  };

  const handleSaveBook1ToSheet = () => {
    if (!onQuickLogEntry || !studentName.trim() || !gradeClass.trim()) return;
    const filledSlotsCount = Object.values(scheduleGrid).filter(Boolean).length;
    const today = new Date().toISOString().slice(0, 10);
    onQuickLogEntry({
      date: today,
      monthPeriod: 'ខែទី១',
      studentName: studentName.trim(),
      gender,
      gradeClass: gradeClass.trim(),
      hasSchedule: 'មាន (✓)',
      parentSigned,
      cctSigned,
      educationPathway: pathway,
      monthlyStatus: 'អនុវត្តបានល្អ',
      homeroomTeacher: homeroomTeacher.trim(),
      note:
        filledSlotsCount > 0
          ? `បានបំពេញកាលវិភាគពេញមួយថ្ងៃ (ឧបសម្ព័ន្ធ ១.១) ចំនួន ${filledSlotsCount} វេន`
          : 'បានរៀបចំកាលវិភាគរៀន និងតារាងជ្រើសរើសគន្លងអប់រំ',
    });
  };

  const handleSaveModelSchoolScoreToSheet = () => {
    if (!onQuickLogEntry || !modelSchoolTotals.hasAnyInput) return;
    const today = new Date().toISOString().slice(0, 10);
    const detailSummary = modelSchoolStandards
      .map((st) => `${st.code}: ${Number(stdScores[st.key] || 0)}/${st.max}`)
      .join(' · ');
    onQuickLogEntry({
      date: today,
      monthPeriod: evalPeriod,
      planLevel: 'ស្វ័យវាយតម្លៃស្តង់ដាសាលាគំរូ ៥ ស្តង់ដា',
      targetUnit: schoolTitle || 'គណៈគ្រប់គ្រងសាលា និង គគស',
      targetArea: 'សរុបស្តង់ដាសាលាគំរូទាំង ៥ ស្តង់ដា',
      completionStatus: 'មានគ្រប់លក្ខខណ្ឌ (✓)',
      monthlyReview: 'បានពិនិត្យ (✓)',
      evidenceReady: 'មាន (✓)',
      scoreOrCount: String(modelSchoolTotals.total),
      note: `${
        schoolLevel === 'secondary' ? 'កម្រិតមធ្យមសិក្សា' : 'កម្រិតបឋមសិក្សា'
      } — ពិន្ទុសរុប ${modelSchoolTotals.total}/${modelSchoolTotals.maxTotal} (${
        modelSchoolTotals.percent
      }% · ${
        modelSchoolTotals.passed ? 'ជាប់ស្តង់ដាសាលាគំរូ ≥៦០%' : 'មិនទាន់ដល់កម្រិត ៦០%'
      }) | ${detailSummary}`,
    });
  };

  return (
    <div className="space-y-6">
      {/* Objective & Official Edition Header */}
      <div className="bg-slate-50 border border-slate-200 rounded-xl p-5">
        <div className="flex flex-col sm:flex-row sm:items-start justify-between gap-4">
          <div>
            <p className="text-xs font-semibold text-blue-900">{guide.editionLabel}</p>
            <h3 className="text-base font-bold text-slate-900 mt-1">{guide.part1TitleKm}</h3>
            <p className="text-sm text-slate-700 mt-1.5 leading-relaxed">{guide.objectiveKm}</p>
          </div>
          {guide.externalPortalUrl && (
            <a
              href={guide.externalPortalUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="px-3.5 py-2 text-xs font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
            >
              <span>{guide.externalPortalLabel || 'បើកប្រព័ន្ធ'}</span>
              <ExternalLink className="w-3.5 h-3.5" />
            </a>
          )}
        </div>
      </div>

      {/* Step-by-Step Implementation Guide & Official Appendices Split */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
        <div className="lg:col-span-7 bg-white border border-slate-200 rounded-xl p-5">
          <div className="flex items-center gap-2 pb-3 border-b border-slate-200">
            <ClipboardList className="w-4 h-4 text-blue-900" />
            <h4 className="text-sm font-bold text-slate-900">
              {book.role === 'principal'
                ? 'ជំហានអនុវត្តជាក់ស្តែងសម្រាប់គណៈគ្រប់គ្រងសាលា'
                : 'ជំហានអនុវត្តជាក់ស្តែងសម្រាប់គ្រូបង្រៀន'}
            </h4>
          </div>
          <ol className="mt-4 space-y-3">
            {guide.part1Steps.map((step, idx) => (
              <li key={idx} className="flex items-start gap-2.5 text-sm text-slate-700 leading-relaxed">
                <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
                <span>{step}</span>
              </li>
            ))}
          </ol>
        </div>

        <div className="lg:col-span-5 bg-white border border-slate-200 rounded-xl p-5">
          <div className="flex items-center justify-between gap-2 pb-3 border-b border-slate-200">
            <div className="flex items-center gap-2">
              <BookOpen className="w-4 h-4 text-blue-900" />
              <h4 className="text-sm font-bold text-slate-900">
                បញ្ជីឧបសម្ព័ន្ធ និងតារាងផ្លូវការក្នុងសៀវភៅនេះ
              </h4>
            </div>
            <span className="text-xs text-slate-500">ចុចដើម្បីបើកប្រើ</span>
          </div>
          <div className="mt-4 divide-y divide-slate-100">
            {guide.appendices.map((app) => {
              const isPart3 = app.part.includes('ផ្នែកទី៣');
              const handleLaunch = () => {
                if (isPart3 && onOpenPart3) {
                  onOpenPart3();
                } else if (onOpenAppendix) {
                  onOpenAppendix(app.code);
                }
              };
              return (
                <div key={app.code} className="py-3 first:pt-0 last:pb-0">
                  <div className="flex items-center justify-between gap-2 text-xs">
                    <span className="font-mono font-semibold text-blue-900">{app.code}</span>
                    <span className="text-slate-500">{app.part}</span>
                  </div>
                  <p className="text-sm font-semibold text-slate-900 mt-0.5">{app.titleKm}</p>
                  <p className="text-xs text-slate-600 mt-0.5 leading-relaxed">{app.purposeKm}</p>
                  {(onOpenAppendix || (isPart3 && onOpenPart3)) && (
                    <button
                      type="button"
                      onClick={handleLaunch}
                      className="no-print mt-2 inline-flex items-center gap-1 text-xs font-semibold text-blue-900 hover:text-blue-700 cursor-pointer"
                    >
                      <span>{isPart3 ? 'បើករបាយការណ៍ផ្នែកទី៣' : 'បើកប្រើមុខងារ'}</span>
                      <ArrowRight className="w-3.5 h-3.5" />
                    </button>
                  )}
                </div>
              );
            })}
          </div>
        </div>
      </div>

      {/* Official Reference Codes / Duties / Levels / Sectors Table */}
      {groupedReferences.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-5 py-3.5 border-b border-slate-200 bg-slate-50">
            <h4 className="text-sm font-bold text-slate-900">
              {guide.referenceSectionTitle || 'តារាងយោងផ្លូវការ'}
            </h4>
          </div>
          <div className="p-5 grid grid-cols-1 md:grid-cols-2 gap-5">
            {groupedReferences.map(([groupTitle, items]) => (
              <div key={groupTitle} className="border border-slate-200 rounded-lg overflow-hidden">
                <div className="px-3.5 py-2 bg-slate-50 border-b border-slate-200 text-xs font-bold text-slate-800">
                  {groupTitle}
                </div>
                <ul className="divide-y divide-slate-100 text-xs">
                  {items.map((item) => (
                    <li key={`${item.code}_${item.labelKm}`} className="px-3.5 py-2.5 flex items-start gap-2.5">
                      <span className="font-mono font-semibold text-blue-900 shrink-0 min-w-[54px]">
                        {item.code}
                      </span>
                      <div className="min-w-0 flex-1">
                        <div className="flex flex-wrap items-center justify-between gap-2">
                          <p className="font-medium text-slate-900">{item.labelKm}</p>
                          {item.url && (
                            <a
                              href={item.url}
                              target="_blank"
                              rel="noopener noreferrer"
                              className="inline-flex items-center gap-1 text-blue-900 hover:text-blue-700 font-medium underline underline-offset-2 shrink-0"
                            >
                              <span>បើកតំណភ្ជាប់</span>
                              <ExternalLink className="w-3 h-3" />
                            </a>
                          )}
                        </div>
                        {item.detailKm && (
                          <p className="text-slate-500 mt-0.5 leading-relaxed">{item.detailKm}</p>
                        )}
                      </div>
                    </li>
                  ))}
                </ul>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Interactive Printable Appendix 1.1 & 1.2 Builder specifically for Teacher Book 1 */}
      {book.id === 'teacher-1' && (
        <div className="print-container bg-white border border-slate-200 rounded-xl p-6 space-y-5">
          <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 pb-4 border-b border-slate-200">
            <div>
              <p className="text-xs font-mono font-semibold text-blue-900">
                ឧបសម្ព័ន្ធ ១.១ និង ១.២ · គំរូអនុវត្តផ្ទាល់
              </p>
              <h4 className="text-base font-bold text-slate-900 mt-0.5">
                តារាងកាលវិភាគរៀនពេញមួយថ្ងៃ និងជ្រើសរើសគន្លងអប់រំរបស់សិស្ស
              </h4>
              <p className="text-xs text-slate-500 mt-0.5">
                បំពេញលេខកូដសកម្មភាព (១–១២) រួចបោះពុម្ពឱ្យអាណាព្យាបាលចុះហត្ថលេខា ឬរក្សាទុកចូលតារាងតាមដាន Google Sheet ផ្ទាល់។
              </p>
            </div>
            <div className="no-print flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={() => window.print()}
                className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg inline-flex items-center gap-1.5 cursor-pointer"
              >
                <Printer className="w-3.5 h-3.5" />
                <span>បោះពុម្ពកាលវិភាគសិស្ស</span>
              </button>
              {onQuickLogEntry && (
                <button
                  type="button"
                  disabled={!tabExists || !studentName.trim() || !gradeClass.trim()}
                  onClick={handleSaveBook1ToSheet}
                  className="px-3.5 py-2 text-xs font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50"
                >
                  <Save className="w-3.5 h-3.5" />
                  <span>រក្សាទុកចូលតារាងតាមដាន Google Sheet</span>
                </button>
              )}
            </div>
          </div>

          {/* Student Header Form */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
            {activeStudents.length > 0 && (
              <div className="no-print sm:col-span-2 lg:col-span-4">
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  ជ្រើសរើសសិស្សពីបញ្ជីទិន្នន័យសិស្ស (Students Google Sheet)
                </label>
                <select
                  value={selectedStudentId}
                  onChange={(e) => handleSelectStudent(e.target.value)}
                  className="w-full max-w-md px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
                >
                  <option value="">-- ជ្រើសរើសសិស្ស ឬវាយបញ្ចូលខាងក្រោម --</option>
                  {activeStudents.map((s) => (
                    <option key={s.studentId} value={s.studentId}>
                      {s.studentId} · {s.fullName} ({s.gender} · ថ្នាក់ {s.gradeClass})
                    </option>
                  ))}
                </select>
              </div>
            )}

            <div>
              <label className="block text-xs font-medium text-slate-600 mb-1">ឈ្មោះសិស្ស *</label>
              <input
                type="text"
                value={studentName}
                onChange={(e) => setStudentName(e.target.value)}
                placeholder="គោត្តនាម-នាមសិស្ស"
                className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-600 mb-1">ភេទ</label>
              <select
                value={gender}
                onChange={(e) => setGender(e.target.value as 'ប្រុស' | 'ស្រី')}
                className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg bg-white"
              >
                <option value="ប្រុស">ប្រុស</option>
                <option value="ស្រី">ស្រី</option>
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-600 mb-1">ថ្នាក់ *</label>
              <input
                type="text"
                value={gradeClass}
                onChange={(e) => setGradeClass(e.target.value)}
                placeholder="ឧ. ៩A ឬ ១០B"
                className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-600 mb-1">
                គន្លងអប់រំ (ឧបសម្ព័ន្ធ ១.២)
              </label>
              <select
                value={pathway}
                onChange={(e) => setPathway(e.target.value)}
                className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg bg-white"
              >
                <option value="គន្លងវិទ្យាសាស្ត្រ">១. គន្លងវិទ្យាសាស្ត្រ</option>
                <option value="គន្លងវិទ្យាសាស្ត្រសង្គម">២. គន្លងវិទ្យាសាស្ត្រសង្គម</option>
                <option value="គន្លងអប់រំវិជ្ជាជីវៈ">៣. គន្លងអប់រំវិជ្ជាជីវៈ</option>
                <option value="មិនទាន់ជ្រើសរើស">មិនទាន់ជ្រើសរើស</option>
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-600 mb-1">គ្រូបន្ទុកថ្នាក់</label>
              <input
                type="text"
                value={homeroomTeacher}
                onChange={(e) => setHomeroomTeacher(e.target.value)}
                placeholder="ឈ្មោះគ្រូបន្ទុកថ្នាក់"
                className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg"
              />
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-600 mb-1">ហត្ថលេខាអាណាព្យាបាល</label>
              <select
                value={parentSigned}
                onChange={(e) => setParentSigned(e.target.value)}
                className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg bg-white"
              >
                <option value="មាន (✓)">មាន (✓)</option>
                <option value="មិនទាន់មាន">មិនទាន់មាន</option>
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-600 mb-1">ហត្ថលេខា គគថ</label>
              <select
                value={cctSigned}
                onChange={(e) => setCctSigned(e.target.value)}
                className="w-full px-3 py-1.5 text-sm border border-slate-300 rounded-lg bg-white"
              >
                <option value="មាន (✓)">មាន (✓)</option>
                <option value="មិនទាន់មាន">មិនទាន់មាន</option>
              </select>
            </div>
          </div>

          {/* Mon–Sun x 6 Time Slots Matrix */}
          <div className="overflow-x-auto border border-slate-200 rounded-lg">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-slate-700 font-semibold">
                  <th className="py-2.5 px-3 whitespace-nowrap">វេន / ម៉ោង</th>
                  {WEEK_DAYS.map((day) => (
                    <th key={day} className="py-2.5 px-2 text-center whitespace-nowrap">
                      {day}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {TIME_SLOTS.map((slot) => (
                  <tr key={slot.id}>
                    <td className="py-2 px-3 whitespace-nowrap bg-slate-50/50">
                      <span className="font-semibold text-slate-900">{slot.period}</span>{' '}
                      <span className="font-mono text-slate-600">{slot.label}</span>
                    </td>
                    {WEEK_DAYS.map((day, dIdx) => {
                      const cellKey = `${slot.id}_${dIdx}`;
                      const cellVal = scheduleGrid[cellKey] || '';
                      return (
                        <td key={day} className="py-1.5 px-1.5">
                          <select
                            aria-label={`${day} ${slot.period} ${slot.label}`}
                            value={cellVal}
                            onChange={(e) => handleCellChange(slot.id, dIdx, e.target.value)}
                            className="w-full min-w-[76px] px-1.5 py-1 text-xs border border-slate-200 rounded bg-white text-slate-800"
                          >
                            {ACTIVITY_CODE_OPTIONS.map((opt) => (
                              <option key={opt.value} value={opt.value}>
                                {opt.value ? `កូដ ${opt.value}` : '—'}
                              </option>
                            ))}
                          </select>
                        </td>
                      );
                    })}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          {/* Official Signature Strip for Printed Schedule */}
          <div className="pt-4 border-t border-slate-200 grid grid-cols-2 sm:grid-cols-4 gap-4 text-center text-xs text-slate-700">
            <div>
              <p className="font-semibold">ហត្ថលេខាសិស្ស</p>
              <p className="text-slate-400 mt-6">{studentName || '..........................'}</p>
            </div>
            <div>
              <p className="font-semibold">អាណាព្យាបាលសិស្ស</p>
              <p className="text-slate-400 mt-6">..........................</p>
            </div>
            <div>
              <p className="font-semibold">គ្រូបន្ទុកថ្នាក់</p>
              <p className="text-slate-400 mt-6">{homeroomTeacher || '..........................'}</p>
            </div>
            <div>
              <p className="font-semibold">ប្រធាន គគថ</p>
              <p className="text-slate-400 mt-6">{schoolTitle ? '..........................' : '..........................'}</p>
            </div>
          </div>
        </div>
      )}

      {/* Interactive Model School 5-Standard Self-Assessment Calculator for Principal Book 2 */}
      {book.id === 'principal-2' && (
        <div className="print-container bg-white border border-slate-200 rounded-xl p-6 space-y-5">
          <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 pb-4 border-b border-slate-200">
            <div>
              <p className="text-xs font-mono font-semibold text-blue-900">
                ឧបសម្ព័ន្ធ ១.៣.គ · ឧបករណ៍ស្វ័យវាយតម្លៃសាលាគំរូ
              </p>
              <h4 className="text-base font-bold text-slate-900 mt-0.5">
                គណនាពិន្ទុស្វ័យវាយតម្លៃស្តង់ដាសាលាគំរូ ទាំង ៥ ស្តង់ដា
              </h4>
              <p className="text-xs text-slate-500 mt-0.5">
                បញ្ចូលពិន្ទុស្តង់ដានីមួយៗ ដើម្បីផ្ទៀងផ្ទាត់កម្រិតជាប់ស្តង់ដា ៦០% និងរក្សាទុកចូលតារាងតាមដាន Google Sheet ផ្ទាល់។
              </p>
            </div>
            <div className="no-print flex flex-wrap items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={() => window.print()}
                className="px-3.5 py-2 text-xs font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg inline-flex items-center gap-1.5 cursor-pointer"
              >
                <Printer className="w-3.5 h-3.5" />
                <span>បោះពុម្ពតារាងពិន្ទុ</span>
              </button>
              {onQuickLogEntry && (
                <button
                  type="button"
                  disabled={!tabExists || !modelSchoolTotals.hasAnyInput}
                  onClick={handleSaveModelSchoolScoreToSheet}
                  className="px-3.5 py-2 text-xs font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50"
                >
                  <Save className="w-3.5 h-3.5" />
                  <span>រក្សាទុកពិន្ទុចូល Google Sheet</span>
                </button>
              )}
            </div>
          </div>

          <div className="no-print grid grid-cols-1 sm:grid-cols-2 gap-3">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                កម្រិតសាលារៀន (ស្តង់ដាក្រសួង ២០២៦)
              </label>
              <select
                value={schoolLevel}
                onChange={(e) => setSchoolLevel(e.target.value as 'secondary' | 'primary')}
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
              >
                <option value="secondary">
                  មធ្យមសិក្សា (៨៣ សូចនាករ · អតិបរមា ៤១៥ ពិន្ទុ · ជាប់ ≥ ២៤៩)
                </option>
                <option value="primary">
                  បឋមសិក្សា (៨២ សូចនាករ · អតិបរមា ៤១០ ពិន្ទុ · ជាប់ ≥ ២៤៦)
                </option>
              </select>
            </div>
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                រយៈពេលវាយតម្លៃ
              </label>
              <select
                value={evalPeriod}
                onChange={(e) => setEvalPeriod(e.target.value)}
                className="w-full px-3 py-2 text-sm border border-slate-300 rounded-lg bg-white"
              >
                <option value="ត្រីមាសទី១">ត្រីមាសទី១</option>
                <option value="ត្រីមាសទី២">ត្រីមាសទី២ (ពាក់កណ្តាលឆ្នាំ)</option>
                <option value="ត្រីមាសទី៣">ត្រីមាសទី៣ (ចុងឆ្នាំសិក្សា)</option>
              </select>
            </div>
          </div>

          <div className="overflow-x-auto border border-slate-200 rounded-lg">
            <table className="w-full text-left border-collapse text-sm">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-xs font-semibold text-slate-700">
                  <th className="py-2.5 px-4">ស្តង់ដា</th>
                  <th className="py-2.5 px-4">បរិយាយស្តង់ដាសាលាគំរូ</th>
                  <th className="py-2.5 px-4 whitespace-nowrap">សូចនាករ</th>
                  <th className="py-2.5 px-4 text-right whitespace-nowrap">អតិបរមា</th>
                  <th className="py-2.5 px-4 text-right whitespace-nowrap">ពិន្ទុសម្រេចបាន</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {modelSchoolStandards.map((st) => (
                  <tr key={st.key}>
                    <td className="py-2.5 px-4 font-semibold text-blue-900 whitespace-nowrap">
                      {st.code}
                    </td>
                    <td className="py-2.5 px-4 text-slate-800">{st.label}</td>
                    <td className="py-2.5 px-4 text-xs text-slate-500 whitespace-nowrap">
                      {st.indicators}
                    </td>
                    <td className="py-2.5 px-4 text-right font-mono tabular-nums text-slate-600">
                      {st.max}
                    </td>
                    <td className="py-2 px-4 text-right">
                      <input
                        type="number"
                        min={0}
                        max={st.max}
                        step="0.5"
                        value={stdScores[st.key]}
                        onChange={(e) =>
                          setStdScores((prev) => ({ ...prev, [st.key]: e.target.value }))
                        }
                        placeholder="0"
                        className="w-24 px-2.5 py-1 text-right font-mono tabular-nums text-sm border border-slate-300 rounded-md focus:outline-none focus:ring-2 focus:ring-blue-700"
                      />
                    </td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="bg-slate-50 border-t border-slate-200 font-bold text-slate-900">
                  <td colSpan={3} className="py-3 px-4">
                    ពិន្ទុសរុបរួម (កម្រិតជាប់ស្តង់ដា ≥ ៦០% ស្មើនឹង {modelSchoolTotals.passThreshold} ពិន្ទុ)
                  </td>
                  <td className="py-3 px-4 text-right font-mono tabular-nums">
                    {modelSchoolTotals.maxTotal}
                  </td>
                  <td className="py-3 px-4 text-right font-mono tabular-nums text-blue-950">
                    {modelSchoolTotals.total} ({modelSchoolTotals.percent}%)
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>

          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pt-2 text-xs">
            <p className="text-slate-600">
              លទ្ធផលវាយតម្លៃបឋម៖{' '}
              <strong
                className={
                  !modelSchoolTotals.hasAnyInput
                    ? 'text-slate-500'
                    : modelSchoolTotals.passed
                    ? 'text-emerald-700'
                    : 'text-amber-700'
                }
              >
                {!modelSchoolTotals.hasAnyInput
                  ? 'សូមបញ្ចូលពិន្ទុស្តង់ដា ១ ដល់ ៥ ខាងលើ'
                  : modelSchoolTotals.passed
                  ? `សម្រេចបានស្តង់ដាសាលាគំរូ (${modelSchoolTotals.percent}% ≥ ៦០%)`
                  : `មិនទាន់គ្រប់ ៦០% ទេ (នៅខ្វះ ${(
                      modelSchoolTotals.passThreshold - modelSchoolTotals.total
                    ).toFixed(1)} ពិន្ទុ)`}
              </strong>
            </p>
            <p className="text-slate-500">
              សាលារៀន៖ <strong className="text-slate-800">{schoolTitle}</strong>
            </p>
          </div>
        </div>
      )}
    </div>
  );
};
