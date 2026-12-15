import React, { useMemo } from 'react';
import {
  ResponsiveContainer,
  AreaChart,
  Area,
  XAxis,
  YAxis,
  CartesianGrid,
  Tooltip,
  BarChart,
  Bar,
  Legend,
} from 'recharts';
import {
  Calendar,
  ArrowUpRight,
  AlertCircle,
  BookOpen,
  FileSpreadsheet,
  Users,
  CheckSquare,
  Award,
  FileBarChart2,
  Layers,
  TrendingUp,
  Target,
} from 'lucide-react';
import {
  AttendanceRecord,
  BookEntryRow,
  DailyReportRecord,
  GovernanceBookConfig,
  StudentRecord,
  WorkspaceRoleFilter,
} from '../types/governance';
import { computeMasterGovernanceMetrics } from '../data/schoolProfile';

interface DashboardAnalyticsProps {
  selectedDate: string;
  onChangeDate: (date: string) => void;
  roleFilter: WorkspaceRoleFilter;
  onChangeRoleFilter: (filter: WorkspaceRoleFilter) => void;
  students: StudentRecord[];
  attendanceRecords: AttendanceRecord[];
  dailyReports: DailyReportRecord[];
  books: GovernanceBookConfig[];
  bookEntriesMap: Record<string, BookEntryRow[]>;
  missingTabCount: number;
  isLoading: boolean;
  onInitializeMissingTabs: () => void;
  onNavigateToBook: (role: 'principal' | 'teacher', bookId: string) => void;
  onNavigateToStudents: () => void;
  onNavigateToAttendance: () => void;
  onNavigateToReports: () => void;
  onNavigateToAppendices?: () => void;
  onNavigateToStudentPlans?: () => void;
}

export const DashboardAnalytics: React.FC<DashboardAnalyticsProps> = ({
  selectedDate,
  onChangeDate,
  roleFilter,
  onChangeRoleFilter,
  students,
  attendanceRecords,
  dailyReports,
  books,
  bookEntriesMap,
  missingTabCount,
  isLoading,
  onInitializeMissingTabs,
  onNavigateToBook,
  onNavigateToStudents,
  onNavigateToAttendance,
  onNavigateToReports,
  onNavigateToAppendices,
  onNavigateToStudentPlans,
}) => {
  const activeStudents = useMemo(
    () => students.filter((s) => s.status === 'កំពុងសិក្សា'),
    [students]
  );

  const femaleActiveCount = useMemo(
    () => activeStudents.filter((s) => s.gender === 'ស្រី').length,
    [activeStudents]
  );

  const dayAttendance = useMemo(
    () => attendanceRecords.filter((r) => r.date === selectedDate),
    [attendanceRecords, selectedDate]
  );

  const dayStats = useMemo(() => {
    const totalLogged = dayAttendance.length;
    const present = dayAttendance.filter((r) => r.status === 'មករៀន').length;
    const excused = dayAttendance.filter((r) => r.status === 'ច្បាប់').length;
    const unexcused = dayAttendance.filter((r) => r.status === 'ឥតច្បាប់').length;
    const rate = totalLogged > 0 ? Math.round((present / totalLogged) * 1000) / 10 : null;
    return { totalLogged, present, excused, unexcused, rate };
  }, [dayAttendance]);

  // Real attendance trend grouped by date (last 10 recorded dates)
  const trendData = useMemo(() => {
    const byDate = new Map<string, { present: number; total: number }>();
    attendanceRecords.forEach((r) => {
      if (!r.date) return;
      const cur = byDate.get(r.date) || { present: 0, total: 0 };
      cur.total += 1;
      if (r.status === 'មករៀន') cur.present += 1;
      byDate.set(r.date, cur);
    });
    return Array.from(byDate.entries())
      .sort((a, b) => a[0].localeCompare(b[0]))
      .slice(-10)
      .map(([date, stats]) => ({
        date: date.slice(5),
        fullDate: date,
        rate: stats.total > 0 ? Math.round((stats.present / stats.total) * 1000) / 10 : 0,
        present: stats.present,
        total: stats.total,
      }));
  }, [attendanceRecords]);

  // Real class breakdown for selected date
  const classBreakdownData = useMemo(() => {
    const byClass = new Map<
      string,
      { gradeClass: string; មករៀន: number; ច្បាប់: number; ឥតច្បាប់: number }
    >();
    dayAttendance.forEach((r) => {
      const cls = r.gradeClass || 'មិនបញ្ជាក់';
      const cur = byClass.get(cls) || { gradeClass: cls, មករៀន: 0, ច្បាប់: 0, ឥតច្បាប់: 0 };
      cur[r.status] += 1;
      byClass.set(cls, cur);
    });
    return Array.from(byClass.values()).sort((a, b) => a.gradeClass.localeCompare(b.gradeClass));
  }, [dayAttendance]);

  // Governance book totals across the 12 books
  const governanceStats = useMemo(() => {
    let principalTotal = 0;
    let teacherTotal = 0;
    let todayTotal = 0;

    books.forEach((b) => {
      const rows = bookEntriesMap[b.id] || [];
      if (b.role === 'principal') principalTotal += rows.length;
      else teacherTotal += rows.length;

      rows.forEach((row) => {
        if (Object.values(row.values).some((v) => v === selectedDate)) {
          todayTotal += 1;
        }
      });
    });

    return {
      total: principalTotal + teacherTotal,
      principalTotal,
      teacherTotal,
      todayTotal,
    };
  }, [books, bookEntriesMap, selectedDate]);

  const visibleBooks = useMemo(() => {
    if (roleFilter === 'all') return books;
    return books.filter((b) => b.role === roleFilter);
  }, [books, roleFilter]);

  const unexcusedAbsentees = useMemo(
    () => dayAttendance.filter((r) => r.status === 'ឥតច្បាប់'),
    [dayAttendance]
  );

  const masterMetrics = useMemo(
    () => computeMasterGovernanceMetrics(books, bookEntriesMap),
    [books, bookEntriesMap]
  );

  const modelScorePct = Math.min(100, Math.round((masterMetrics.p2HighestModelScore / 345) * 100));

  return (
    <div className="space-y-6">
      {/* Missing Tabs Action Strip */}
      {missingTabCount > 0 && (
        <div className="bg-amber-50/90 border border-amber-200/90 rounded-2xl p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div className="flex items-start gap-3">
            <AlertCircle className="w-5 h-5 text-amber-600 shrink-0 mt-0.5" />
            <div className="text-sm text-amber-950">
              <p className="font-semibold">
                ឯកសារ Google Sheet នេះខ្វះផ្ទាំងទិន្នន័យស្តង់ដារចំនួន{' '}
                <span className="font-mono tabular-nums">{missingTabCount}</span> Tabs
              </p>
              <p className="text-xs text-amber-800 mt-0.5">
                អ្នកអាចចុចប៊ូតុងខាងស្តាំ ដើម្បីបង្កើតផ្ទាំងសៀវភៅអភិបាលកិច្ច និងទិន្នន័យសិស្សដែលខ្វះដោយស្វ័យប្រវត្តិ។
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onInitializeMissingTabs}
            className="px-4 py-2 text-xs font-semibold text-white bg-amber-600 hover:bg-amber-700 rounded-xl transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            បន្ថែម Tabs ដែលខ្វះដោយស្វ័យប្រវត្តិ
          </button>
        </div>
      )}

      {/* Modern Workspace Filter & Action Header */}
      <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
        <div className="inline-flex items-center p-1 bg-slate-200/70 rounded-xl self-start">
          {(
            [
              { id: 'all', label: 'ទិដ្ឋភាពរួម (១២)' },
              { id: 'principal', label: 'គណៈគ្រប់គ្រង (៦)' },
              { id: 'teacher', label: 'គ្រូបង្រៀន (៦)' },
            ] as const
          ).map((tab) => (
            <button
              key={tab.id}
              type="button"
              onClick={() => onChangeRoleFilter(tab.id)}
              className={`px-3.5 py-1.5 text-xs font-semibold rounded-lg transition-all whitespace-nowrap cursor-pointer ${
                roleFilter === tab.id
                  ? 'bg-white text-slate-950 shadow-xs'
                  : 'text-slate-600 hover:text-slate-950'
              }`}
            >
              {tab.label}
            </button>
          ))}
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <div className="flex items-center gap-2 border border-slate-200/90 rounded-xl px-3 py-1.5 bg-white shadow-2xs">
            <Calendar className="w-4 h-4 text-slate-400" />
            <input
              type="date"
              value={selectedDate}
              onChange={(e) => onChangeDate(e.target.value)}
              aria-label="ជ្រើសរើសកាលបរិច្ឆេទវិភាគ"
              className="text-xs sm:text-sm font-mono text-slate-800 bg-transparent focus:outline-none"
            />
          </div>

          {onNavigateToStudentPlans && (
            <button
              type="button"
              onClick={onNavigateToStudentPlans}
              className="px-3.5 py-2 text-xs font-semibold text-blue-800 bg-blue-50 border border-blue-200/80 hover:bg-blue-100 rounded-xl transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Target className="w-3.5 h-3.5 text-blue-700" />
              <span>ផែនការសិស្ស (១.១)</span>
            </button>
          )}

          {onNavigateToAppendices && (
            <button
              type="button"
              onClick={onNavigateToAppendices}
              className="px-3.5 py-2 text-xs font-semibold text-slate-700 bg-white border border-slate-200/90 hover:bg-slate-50 hover:border-slate-300 rounded-xl transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
            >
              <Layers className="w-3.5 h-3.5 text-blue-700" />
              <span>មុខងារឧបសម្ព័ន្ធ</span>
            </button>
          )}

          <button
            type="button"
            onClick={onNavigateToReports}
            className="px-4 py-2 text-xs font-semibold text-white bg-[#0B1324] hover:bg-blue-800 rounded-xl shadow-xs transition-colors inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <FileBarChart2 className="w-3.5 h-3.5" />
            <span>របាយការណ៍ប្រចាំថ្ងៃ</span>
          </button>
        </div>
      </div>

      {/* 4-Column Modern KPI Strip */}
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
        <div className="surface-card rounded-2xl p-5 flex flex-col justify-between">
          <div className="flex items-center justify-between gap-2">
            <p className="text-xs font-medium text-slate-500">សិស្សកំពុងសិក្សាសរុប</p>
            <span className="w-8 h-8 rounded-xl bg-blue-50 text-blue-700 flex items-center justify-center shrink-0">
              <Users className="w-4 h-4" />
            </span>
          </div>
          {isLoading ? (
            <div className="h-9 w-24 bg-slate-100 rounded-lg animate-pulse mt-3" />
          ) : (
            <p className="text-3xl font-bold font-mono tabular-nums text-slate-950 mt-3 tracking-tight">
              {activeStudents.length}
            </p>
          )}
          <p className="text-xs text-slate-500 mt-3 pt-3 border-t border-slate-100">
            ស្រី{' '}
            <span className="font-mono tabular-nums font-semibold text-slate-800">
              {femaleActiveCount}
            </span>{' '}
            · ក្នុងបញ្ជីសរុប{' '}
            <span className="font-mono tabular-nums font-semibold text-slate-800">
              {students.length}
            </span>
          </p>
        </div>

        <div className="surface-card rounded-2xl p-5 flex flex-col justify-between">
          <div className="flex items-center justify-between gap-2">
            <p className="text-xs font-medium text-slate-500">អត្រាវត្តមាន ({selectedDate})</p>
            <span className="w-8 h-8 rounded-xl bg-emerald-50 text-emerald-700 flex items-center justify-center shrink-0">
              <CheckSquare className="w-4 h-4" />
            </span>
          </div>
          {isLoading ? (
            <div className="h-9 w-24 bg-slate-100 rounded-lg animate-pulse mt-3" />
          ) : (
            <p className="text-3xl font-bold font-mono tabular-nums text-emerald-700 mt-3 tracking-tight">
              {dayStats.rate !== null ? `${dayStats.rate}%` : '—'}
            </p>
          )}
          <p className="text-xs text-slate-500 mt-3 pt-3 border-t border-slate-100">
            មក{' '}
            <span className="font-mono tabular-nums font-semibold text-slate-800">
              {dayStats.present}
            </span>{' '}
            · ច្បាប់{' '}
            <span className="font-mono tabular-nums font-semibold text-amber-700">
              {dayStats.excused}
            </span>{' '}
            · ឥតច្បាប់{' '}
            <span className="font-mono tabular-nums font-semibold text-rose-700">
              {dayStats.unexcused}
            </span>
          </p>
        </div>

        <div className="surface-card rounded-2xl p-5 flex flex-col justify-between">
          <div className="flex items-center justify-between gap-2">
            <p className="text-xs font-medium text-slate-500">កំណត់ត្រាសៀវភៅ (១២ ក្បាល)</p>
            <span className="w-8 h-8 rounded-xl bg-indigo-50 text-indigo-700 flex items-center justify-center shrink-0">
              <BookOpen className="w-4 h-4" />
            </span>
          </div>
          {isLoading ? (
            <div className="h-9 w-24 bg-slate-100 rounded-lg animate-pulse mt-3" />
          ) : (
            <p className="text-3xl font-bold font-mono tabular-nums text-blue-900 mt-3 tracking-tight">
              {governanceStats.total}
            </p>
          )}
          <p className="text-xs text-slate-500 mt-3 pt-3 border-t border-slate-100">
            នាយក{' '}
            <span className="font-mono tabular-nums font-semibold text-slate-800">
              {governanceStats.principalTotal}
            </span>{' '}
            · គ្រូ{' '}
            <span className="font-mono tabular-nums font-semibold text-slate-800">
              {governanceStats.teacherTotal}
            </span>{' '}
            · ថ្ងៃនេះ{' '}
            <span className="font-mono tabular-nums font-semibold text-blue-700">
              {governanceStats.todayTotal}
            </span>
          </p>
        </div>

        <div className="surface-card rounded-2xl p-5 flex flex-col justify-between">
          <div className="flex items-center justify-between gap-2">
            <p className="text-xs font-medium text-slate-500">របាយការណ៍បានរក្សាទុក</p>
            <span className="w-8 h-8 rounded-xl bg-slate-100 text-slate-700 flex items-center justify-center shrink-0">
              <TrendingUp className="w-4 h-4" />
            </span>
          </div>
          {isLoading ? (
            <div className="h-9 w-24 bg-slate-100 rounded-lg animate-pulse mt-3" />
          ) : (
            <p className="text-3xl font-bold font-mono tabular-nums text-slate-950 mt-3 tracking-tight">
              {dailyReports.length}
            </p>
          )}
          <p className="text-xs text-slate-500 mt-3 pt-3 border-t border-slate-100">
            {dailyReports[0]
              ? `ចុងក្រោយ៖ ${dailyReports[0].date}`
              : 'មិនទាន់មានរបាយការណ៍រក្សាទុកទេ'}
          </p>
        </div>
      </div>

      {/* Streamlined Quick Action Bar */}
      <div className="surface-card rounded-2xl px-5 py-3.5 flex flex-wrap items-center justify-between gap-3">
        <span className="text-xs font-semibold text-slate-500">ផ្លូវកាត់ប្រចាំថ្ងៃ</span>
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={onNavigateToAttendance}
            className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-slate-50 hover:bg-slate-100 border border-slate-200/80 rounded-xl inline-flex items-center gap-1.5 transition-colors cursor-pointer"
          >
            <CheckSquare className="w-3.5 h-3.5 text-emerald-600" />
            <span>ស្រង់វត្តមានថ្ងៃនេះ</span>
          </button>
          <button
            type="button"
            onClick={onNavigateToStudents}
            className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-slate-50 hover:bg-slate-100 border border-slate-200/80 rounded-xl inline-flex items-center gap-1.5 transition-colors cursor-pointer"
          >
            <Users className="w-3.5 h-3.5 text-blue-700" />
            <span>គ្រប់គ្រងបញ្ជីសិស្ស</span>
          </button>
          <button
            type="button"
            onClick={() => onNavigateToBook('principal', 'principal-1')}
            className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-slate-50 hover:bg-slate-100 border border-slate-200/80 rounded-xl inline-flex items-center gap-1.5 transition-colors cursor-pointer"
          >
            <Award className="w-3.5 h-3.5 text-indigo-700" />
            <span>តេស្តស្តង់ដា (ន-០១)</span>
          </button>
          <button
            type="button"
            onClick={() => onNavigateToBook('principal', 'principal-2')}
            className="px-3 py-1.5 text-xs font-medium text-slate-700 bg-slate-50 hover:bg-slate-100 border border-slate-200/80 rounded-xl inline-flex items-center gap-1.5 transition-colors cursor-pointer"
          >
            <BookOpen className="w-3.5 h-3.5 text-blue-700" />
            <span>ពិន្ទុសាលាគំរូ (ន-០២)</span>
          </button>
        </div>
      </div>

      {/* Live Cross-Book MoEYS 2026 Governance Scorecard */}
      <div className="space-y-3.5">
        <div className="flex flex-col sm:flex-row sm:items-end justify-between gap-1 px-0.5">
          <div>
            <h2 className="text-base font-bold text-slate-950 tracking-tight">
              សូចនាករអភិបាលកិច្ចសាលារៀន MoEYS ២០២៦
            </h2>
            <p className="text-xs text-slate-500 mt-0.5">
              គណនាដោយស្វ័យប្រវត្តិពីទិន្នន័យជាក់ស្តែងទាំង ១២ សៀវភៅ — ចុចដើម្បីបើកសៀវភៅផ្ទាល់
            </p>
          </div>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-3 gap-4">
          <button
            type="button"
            onClick={() => onNavigateToBook('principal', 'principal-1')}
            className="surface-card-interactive text-left p-5 rounded-2xl cursor-pointer group"
          >
            <div className="flex items-center justify-between text-xs text-slate-500">
              <span>តេស្តស្តង់ដា ABC / DEF · ន-០១</span>
              <ArrowUpRight className="w-4 h-4 text-slate-400 group-hover:text-blue-700 transition-colors" />
            </div>
            <p className="text-2xl font-bold font-mono tabular-nums text-slate-950 mt-2">
              {masterMetrics.p1PassRate !== null ? `${masterMetrics.p1PassRate}% ABC` : '—'}
            </p>
            {masterMetrics.p1PassRate !== null && (
              <div className="mt-2.5 h-1.5 w-full bg-slate-100 rounded-full overflow-hidden">
                <div
                  className="h-full bg-blue-600 rounded-full"
                  style={{ width: `${Math.min(100, masterMetrics.p1PassRate)}%` }}
                />
              </div>
            )}
            <p className="text-xs text-slate-500 mt-2.5">
              ABC {masterMetrics.p1TotalABC} · DEF {masterMetrics.p1TotalDEF} · {masterMetrics.p1Sessions} សម័យ
            </p>
          </button>

          <button
            type="button"
            onClick={() => onNavigateToBook('principal', 'principal-2')}
            className="surface-card-interactive text-left p-5 rounded-2xl cursor-pointer group"
          >
            <div className="flex items-center justify-between text-xs text-slate-500">
              <span>ស្តង់ដាសាលាគំរូ ៥ ស្តង់ដា · ន-០២</span>
              <ArrowUpRight className="w-4 h-4 text-slate-400 group-hover:text-blue-700 transition-colors" />
            </div>
            <p className="text-2xl font-bold font-mono tabular-nums text-slate-950 mt-2">
              {masterMetrics.p2HighestModelScore > 0
                ? `${masterMetrics.p2HighestModelScore} ពិន្ទុ`
                : '—'}
            </p>
            {masterMetrics.p2HighestModelScore > 0 && (
              <div className="mt-2.5 h-1.5 w-full bg-slate-100 rounded-full overflow-hidden">
                <div
                  className="h-full bg-emerald-600 rounded-full"
                  style={{ width: `${modelScorePct}%` }}
                />
              </div>
            )}
            <p className="text-xs text-slate-500 mt-2.5">
              ផែនការ {masterMetrics.p2TotalPlans} · ស្វ័យវាយតម្លៃ {masterMetrics.p2SelfEvalCount} លើក (≥២៤៦ ជាប់)
            </p>
          </button>

          <button
            type="button"
            onClick={() => onNavigateToBook('principal', 'principal-3')}
            className="surface-card-interactive text-left p-5 rounded-2xl cursor-pointer group"
          >
            <div className="flex items-center justify-between text-xs text-slate-500">
              <span>គគថ / គគស & សហគមន៍ · ន-០៣</span>
              <ArrowUpRight className="w-4 h-4 text-slate-400 group-hover:text-blue-700 transition-colors" />
            </div>
            <p className="text-2xl font-bold font-mono tabular-nums text-emerald-700 mt-2">
              {masterMetrics.p3CommunityRiel > 0
                ? `${masterMetrics.p3CommunityRiel.toLocaleString('en-US')} ៛`
                : `${masterMetrics.p3TotalRecords} កំណត់ត្រា`}
            </p>
            <p className="text-xs text-slate-500 mt-2.5">
              សង្កេតថ្នាក់ {masterMetrics.p3ParentObservations} លើក · ជួយសិស្ស {masterMetrics.p3StudentsHelped} នាក់
            </p>
          </button>

          <button
            type="button"
            onClick={() => onNavigateToBook('principal', 'principal-4')}
            className="surface-card-interactive text-left p-5 rounded-2xl cursor-pointer group"
          >
            <div className="flex items-center justify-between text-xs text-slate-500">
              <span>កិច្ចព្រមព្រៀងបុគ្គលិក ៧ តួនាទី · ន-០៤</span>
              <ArrowUpRight className="w-4 h-4 text-slate-400 group-hover:text-blue-700 transition-colors" />
            </div>
            <p className="text-2xl font-bold font-mono tabular-nums text-slate-950 mt-2">
              {masterMetrics.p4SignedAgreements} / {masterMetrics.p4TotalStaff} នាក់
            </p>
            <p className="text-xs text-slate-500 mt-2.5">
              បុគ្គលិក / គ្រូឆ្នើមប្រចាំឆ្នាំ៖ {masterMetrics.p4OutstandingStaff} នាក់
            </p>
          </button>

          <button
            type="button"
            onClick={() => onNavigateToBook('teacher', 'teacher-3')}
            className="surface-card-interactive text-left p-5 rounded-2xl cursor-pointer group"
          >
            <div className="flex items-center justify-between text-xs text-slate-500">
              <span>ស្វ័យសិក្សា MoEYS-EdTech · គ-០១ & គ-០៣</span>
              <ArrowUpRight className="w-4 h-4 text-slate-400 group-hover:text-blue-700 transition-colors" />
            </div>
            <p className="text-2xl font-bold font-mono tabular-nums text-blue-900 mt-2">
              {masterMetrics.t3TotalExercises.toLocaleString('en-US')} លំហាត់
            </p>
            <p className="text-xs text-slate-500 mt-2.5">
              កាលវិភាគ {masterMetrics.t1HasSchedule} · ប្រើ App {masterMetrics.t3TotalStudents} · ទាញទិន្នន័យ {masterMetrics.t4AvgPullPercent}%
            </p>
          </button>

          <button
            type="button"
            onClick={() => onNavigateToBook('teacher', 'teacher-6')}
            className="surface-card-interactive text-left p-5 rounded-2xl cursor-pointer group"
          >
            <div className="flex items-center justify-between text-xs text-slate-500">
              <span>សិស្សលំបាក STEAM & វិជ្ជាជីវៈ · គ-០២, ០៥, ០៦</span>
              <ArrowUpRight className="w-4 h-4 text-slate-400 group-hover:text-blue-700 transition-colors" />
            </div>
            <p className="text-2xl font-bold font-mono tabular-nums text-emerald-700 mt-2">
              {masterMetrics.t6TotalIncomeRiel > 0
                ? `${masterMetrics.t6TotalIncomeRiel.toLocaleString('en-US')} ៛`
                : `${masterMetrics.t2VulnerableHelped + masterMetrics.p3StudentsHelped} សិស្ស`}
            </p>
            <p className="text-xs text-slate-500 mt-2.5">
              ជួយសិស្សលំបាក {masterMetrics.t2VulnerableHelped} · STEAM {masterMetrics.t5TotalProjects} · វិជ្ជាជីវៈ {masterMetrics.t6TotalStudents}
            </p>
          </button>
        </div>
      </div>

      {/* Charts Row */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
        {/* Attendance Trend Chart */}
        <div className="lg:col-span-7 surface-card rounded-2xl p-6">
          <div className="flex items-center justify-between mb-5">
            <div>
              <h3 className="text-base font-bold text-slate-950">
                និន្នាការអត្រាវត្តមានសិស្សប្រចាំថ្ងៃ (%)
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                ទិន្នន័យជាក់ស្តែងពីផ្ទាំង Daily_Attendance ក្នុង Google Sheets
              </p>
            </div>
            <button
              type="button"
              onClick={onNavigateToAttendance}
              className="text-xs font-semibold text-blue-700 hover:text-blue-900 flex items-center gap-1 cursor-pointer"
            >
              <span>ស្រង់វត្តមាន</span>
              <ArrowUpRight className="w-3.5 h-3.5" />
            </button>
          </div>

          {trendData.length === 0 ? (
            <div className="h-64 flex flex-col items-center justify-center text-center border border-dashed border-slate-200 rounded-xl p-6 bg-slate-50/50">
              <FileSpreadsheet className="w-8 h-8 text-slate-300 mb-2" />
              <p className="text-sm font-semibold text-slate-700">
                មិនទាន់មានទិន្នន័យវត្តមានសម្រាប់បង្ហាញក្រាហ្វទេ
              </p>
              <p className="text-xs text-slate-500 mt-1 max-w-sm">
                ក្រាហ្វវិភាគនឹងបង្ហាញដោយស្វ័យប្រវត្តិ នៅពេលអ្នកចាប់ផ្តើមស្រង់វត្តមានសិស្សប្រចាំថ្ងៃ។
              </p>
            </div>
          ) : (
            <div className="h-64 w-full">
              <ResponsiveContainer width="100%" height="100%">
                <AreaChart data={trendData} margin={{ top: 10, right: 16, left: -10, bottom: 0 }}>
                  <defs>
                    <linearGradient id="attendanceFillModern" x1="0" y1="0" x2="0" y2="1">
                      <stop offset="5%" stopColor="#1D4ED8" stopOpacity={0.22} />
                      <stop offset="95%" stopColor="#1D4ED8" stopOpacity={0.0} />
                    </linearGradient>
                  </defs>
                  <CartesianGrid strokeDasharray="3 3" stroke="#EDF2F7" vertical={false} />
                  <XAxis dataKey="date" tick={{ fontSize: 11, fill: '#64748B' }} axisLine={false} tickLine={false} />
                  <YAxis domain={[0, 100]} tick={{ fontSize: 11, fill: '#64748B' }} unit="%" axisLine={false} tickLine={false} />
                  <Tooltip
                    contentStyle={{
                      borderRadius: '12px',
                      border: '1px solid #E2E8F0',
                      boxShadow: '0 8px 20px -6px rgba(15,23,42,0.12)',
                      fontSize: '12px',
                    }}
                    formatter={(value) => [`${value ?? 0}%`, 'អត្រាវត្តមាន']}
                    labelFormatter={(label) => `កាលបរិច្ឆេទ៖ ${label}`}
                  />
                  <Area
                    type="monotone"
                    dataKey="rate"
                    stroke="#1D4ED8"
                    strokeWidth={2.5}
                    fillOpacity={1}
                    fill="url(#attendanceFillModern)"
                  />
                </AreaChart>
              </ResponsiveContainer>
            </div>
          )}
        </div>

        {/* Class Attendance Breakdown for Selected Date */}
        <div className="lg:col-span-5 surface-card rounded-2xl p-6">
          <div className="mb-5">
            <h3 className="text-base font-bold text-slate-950">
              វត្តមានតាមថ្នាក់ ({selectedDate})
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              ប្រៀបធៀបសិស្សមករៀន ច្បាប់ និងឥតច្បាប់តាមថ្នាក់រៀន
            </p>
          </div>

          {classBreakdownData.length === 0 ? (
            <div className="h-64 flex flex-col items-center justify-center text-center border border-dashed border-slate-200 rounded-xl p-6 bg-slate-50/50">
              <p className="text-sm font-semibold text-slate-700">
                មិនទាន់មានកំណត់ត្រាវត្តមានសម្រាប់ថ្ងៃទី {selectedDate} ទេ
              </p>
              <button
                type="button"
                onClick={onNavigateToAttendance}
                className="mt-3 px-4 py-2 text-xs font-semibold text-blue-700 bg-blue-50 hover:bg-blue-100 rounded-xl transition-colors cursor-pointer"
              >
                ចាប់ផ្តើមស្រង់វត្តមានថ្ងៃនេះ
              </button>
            </div>
          ) : (
            <div className="h-64 w-full">
              <ResponsiveContainer width="100%" height="100%">
                <BarChart
                  data={classBreakdownData}
                  margin={{ top: 10, right: 12, left: -16, bottom: 0 }}
                >
                  <CartesianGrid strokeDasharray="3 3" stroke="#EDF2F7" vertical={false} />
                  <XAxis dataKey="gradeClass" tick={{ fontSize: 11, fill: '#64748B' }} axisLine={false} tickLine={false} />
                  <YAxis allowDecimals={false} tick={{ fontSize: 11, fill: '#64748B' }} axisLine={false} tickLine={false} />
                  <Tooltip
                    contentStyle={{
                      borderRadius: '12px',
                      border: '1px solid #E2E8F0',
                      boxShadow: '0 8px 20px -6px rgba(15,23,42,0.12)',
                      fontSize: '12px',
                    }}
                  />
                  <Legend wrapperStyle={{ fontSize: '12px' }} />
                  <Bar dataKey="មករៀន" stackId="a" fill="#059669" radius={[0, 0, 0, 0]} />
                  <Bar dataKey="ច្បាប់" stackId="a" fill="#D97706" />
                  <Bar dataKey="ឥតច្បាប់" stackId="a" fill="#E11D48" radius={[6, 6, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          )}
        </div>
      </div>

      {/* Bottom Split: 12 Governance Books Registry + Unexcused Absentees Follow-up */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
        <div className="lg:col-span-8 surface-card rounded-2xl overflow-hidden">
          <div className="px-6 py-4 border-b border-slate-100 flex items-center justify-between">
            <div>
              <h3 className="text-base font-bold text-slate-950">
                ស្ថានភាពកំណត់ត្រាសៀវភៅអភិបាលកិច្ច
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                ចុចលើសៀវភៅណាមួយ ដើម្បីបើកមើល បន្ថែមកំណត់ត្រា ឬនាំចេញ Excel / PDF
              </p>
            </div>
            <BookOpen className="w-4 h-4 text-slate-400" />
          </div>

          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-100 bg-slate-50/70 text-xs font-semibold text-slate-500">
                  <th className="py-3 px-4 whitespace-nowrap">កូដ</th>
                  <th className="py-3 px-4">ឈ្មោះសៀវភៅអភិបាលកិច្ច</th>
                  <th className="py-3 px-4 whitespace-nowrap">លទ្ធផលសង្ខេបផ្ទាល់</th>
                  <th className="py-3 px-4 text-right whitespace-nowrap">កំណត់ត្រា</th>
                  <th className="py-3 px-4 text-right whitespace-nowrap">បើក</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm">
                {visibleBooks.map((book) => {
                  const rows = bookEntriesMap[book.id] || [];
                  return (
                    <tr
                      key={book.id}
                      onClick={() => onNavigateToBook(book.role, book.id)}
                      className="hover:bg-blue-50/40 transition-colors cursor-pointer group"
                    >
                      <td className="py-3 px-4 font-mono text-xs font-bold text-blue-700 whitespace-nowrap">
                        {book.code}
                      </td>
                      <td className="py-3 px-4">
                        <p className="font-semibold text-slate-900 group-hover:text-blue-900 transition-colors">
                          {book.titleKm}
                        </p>
                        <p className="text-xs font-mono text-slate-400 mt-0.5">
                          {book.role === 'principal' ? 'គណៈគ្រប់គ្រង' : 'គ្រូបង្រៀន'} · {book.sheetName}
                        </p>
                      </td>
                      <td className="py-3 px-4 text-xs text-slate-600 whitespace-nowrap">
                        {masterMetrics.perBookHighlight[book.id] || '—'}
                      </td>
                      <td className="py-3 px-4 text-right font-mono tabular-nums font-bold text-slate-900">
                        {rows.length}
                      </td>
                      <td className="py-3 px-4 text-right text-slate-400 group-hover:text-blue-700">
                        <ArrowUpRight className="w-4 h-4 inline" />
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>

        {/* Unexcused Absentees Alert Panel */}
        <div className="lg:col-span-4 surface-card rounded-2xl overflow-hidden flex flex-col">
          <div className="px-6 py-4 border-b border-slate-100">
            <h3 className="text-base font-bold text-slate-950">
              សិស្សអវត្តមានឥតច្បាប់ ({selectedDate})
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              បញ្ជីតាមដាន និងទំនាក់ទំនងអាណាព្យាបាលប្រចាំថ្ងៃ
            </p>
          </div>

          <div className="flex-1 divide-y divide-slate-100">
            {unexcusedAbsentees.length === 0 ? (
              <div className="p-8 text-center">
                <p className="text-sm font-semibold text-slate-700">
                  មិនមានសិស្សអវត្តមានឥតច្បាប់ទេ
                </p>
                <p className="text-xs text-slate-500 mt-1">
                  {dayAttendance.length === 0
                    ? `មិនទាន់មានទិន្នន័យវត្តមានសម្រាប់ថ្ងៃទី ${selectedDate} នៅឡើយ។`
                    : 'សិស្សទាំងអស់បានមករៀន ឬមានច្បាប់ត្រឹមត្រូវ។'}
                </p>
              </div>
            ) : (
              unexcusedAbsentees.map((rec) => {
                const studentMatch = students.find((s) => s.studentId === rec.studentId);
                return (
                  <div key={rec.rowNumber} className="px-6 py-3.5 hover:bg-slate-50/70 transition-colors">
                    <div className="flex items-center justify-between gap-2">
                      <p className="text-sm font-semibold text-slate-900">{rec.studentName}</p>
                      <span className="font-mono text-xs text-slate-500">{rec.gradeClass}</span>
                    </div>
                    <p className="text-xs text-slate-500 mt-1">
                      អាណាព្យាបាល៖ {studentMatch?.guardianName || '—'} ·{' '}
                      <span className="font-mono">{studentMatch?.guardianPhone || 'មិនមានលេខ'}</span>
                    </p>
                    {rec.reason && (
                      <p className="text-xs text-rose-700 mt-1">កំណត់សម្គាល់៖ {rec.reason}</p>
                    )}
                  </div>
                );
              })
            )}
          </div>
        </div>
      </div>
    </div>
  );
};
