import React, { useMemo, useState } from 'react';
import {
  Calendar,
  Copy,
  Check,
  Save,
  FileText,
  FileBarChart2,
  ClipboardList,
} from 'lucide-react';
import {
  AttendanceRecord,
  BookEntryRow,
  DailyReportRecord,
  GovernanceBookConfig,
  SchoolProfile,
  StudentRecord,
} from '../types/governance';
import { computeMasterGovernanceMetrics } from '../data/schoolProfile';
import {
  AppendixExportColumn,
  exportKeyValueFormToAppendixExcel,
  exportOfficialAppendixPdf,
  exportTableToAppendixExcel,
  parseKeyValueFormFromExcelRows,
  readExcelFileRows,
} from '../services/appendixExportImport';
import { ExcelPdfToolbar } from './ExcelPdfToolbar';

interface DailyReportsViewProps {
  schoolTitle: string;
  schoolProfile: SchoolProfile;
  selectedDate: string;
  onChangeDate: (date: string) => void;
  students: StudentRecord[];
  attendanceRecords: AttendanceRecord[];
  books: GovernanceBookConfig[];
  bookEntriesMap: Record<string, BookEntryRow[]>;
  dailyReports: DailyReportRecord[];
  hasReportsTab: boolean;
  generatedByLabel: string;
  onSaveDailyReport: (report: Omit<DailyReportRecord, 'rowNumber'>) => void;
  onInitializeMissingTabs: () => void;
}

export const DailyReportsView: React.FC<DailyReportsViewProps> = ({
  schoolTitle,
  schoolProfile,
  selectedDate,
  onChangeDate,
  students,
  attendanceRecords,
  books,
  bookEntriesMap,
  dailyReports,
  hasReportsTab,
  generatedByLabel,
  onSaveDailyReport,
  onInitializeMissingTabs,
}) => {
  const [reportTab, setReportTab] = useState<'daily' | 'master'>('daily');
  const [highlights, setHighlights] = useState('');
  const [masterNotes, setMasterNotes] = useState('');
  const [copied, setCopied] = useState(false);

  const officialSchoolName = schoolProfile.schoolName || schoolTitle;

  const computedReport = useMemo(() => {
    const activeStudents = students.filter((s) => s.status === 'កំពុងសិក្សា');
    const femaleStudents = activeStudents.filter((s) => s.gender === 'ស្រី').length;
    const dayAttendance = attendanceRecords.filter((r) => r.date === selectedDate);

    const presentCount = dayAttendance.filter((r) => r.status === 'មករៀន').length;
    const excusedCount = dayAttendance.filter((r) => r.status === 'ច្បាប់').length;
    const unexcusedCount = dayAttendance.filter((r) => r.status === 'ឥតច្បាប់').length;
    const totalLogged = dayAttendance.length;
    const attendanceRate =
      totalLogged > 0 ? Math.round((presentCount / totalLogged) * 1000) / 10 : 0;

    const classSet = new Set(dayAttendance.map((r) => r.gradeClass).filter(Boolean));

    let principalEntries = 0;
    let teacherEntries = 0;
    const activeBookSummaries: Array<{ code: string; titleKm: string; countToday: number }> = [];

    books.forEach((book) => {
      const rows = bookEntriesMap[book.id] || [];
      const countToday = rows.filter((row) =>
        Object.values(row.values).some((v) => v === selectedDate)
      ).length;

      if (countToday > 0) {
        if (book.role === 'principal') principalEntries += countToday;
        else teacherEntries += countToday;
        activeBookSummaries.push({
          code: book.code,
          titleKm: book.titleKm,
          countToday,
        });
      }
    });

    const absenteesList = dayAttendance.filter((r) => r.status !== 'មករៀន');

    return {
      date: selectedDate,
      totalStudents: activeStudents.length,
      femaleStudents,
      presentCount,
      excusedCount,
      unexcusedCount,
      attendanceRate,
      classesReported: classSet.size,
      principalEntries,
      teacherEntries,
      activeBookSummaries,
      absenteesList,
    };
  }, [students, attendanceRecords, books, bookEntriesMap, selectedDate]);

  const masterMetrics = useMemo(
    () => computeMasterGovernanceMetrics(books, bookEntriesMap),
    [books, bookEntriesMap]
  );

  const principalBooks = useMemo(
    () => books.filter((b) => b.role === 'principal').sort((a, b) => a.order - b.order),
    [books]
  );

  const teacherBooks = useMemo(
    () => books.filter((b) => b.role === 'teacher').sort((a, b) => a.order - b.order),
    [books]
  );

  const telegramText = useMemo(() => {
    if (reportTab === 'master') {
      const lines = [
        `របាយការណ៍សរុបប្រព័ន្ធអភិបាលកិច្ចសាលារៀន (MoEYS ២០២៦)`,
        `សាលារៀន៖ ${officialSchoolName} · ឆ្នាំសិក្សា ${schoolProfile.academicYear}`,
        `${schoolProfile.district}`,
        `កាលបរិច្ឆេទបូកសរុប៖ ${selectedDate}`,
        `--------------------------------`,
        `១. ទិន្នន័យសិស្សសរុប៖ ${computedReport.totalStudents} នាក់ (ស្រី ${computedReport.femaleStudents} នាក់)`,
        `២. សៀវភៅគណៈគ្រប់គ្រង/នាយកទាំង ៦៖`,
        ...principalBooks.map(
          (b) =>
            `- ${b.code}៖ ${masterMetrics.perBookHighlight[b.id] || '—'} (${(bookEntriesMap[b.id] || []).length} កំណត់ត្រា)`
        ),
        `៣. សៀវភៅគ្រូបង្រៀនទាំង ៦៖`,
        ...teacherBooks.map(
          (b) =>
            `- ${b.code}៖ ${masterMetrics.perBookHighlight[b.id] || '—'} (${(bookEntriesMap[b.id] || []).length} កំណត់ត្រា)`
        ),
      ];
      if (masterNotes.trim()) {
        lines.push(`៤. សេចក្តីសន្និដ្ឋាន និងសំណូមពរ៖ ${masterNotes.trim()}`);
      }
      lines.push(`អ្នករៀបចំ៖ ${generatedByLabel}`);
      return lines.join('\n');
    }

    const lines = [
      `របាយការណ៍អភិបាលកិច្ច និងវត្តមានសិស្សប្រចាំថ្ងៃ`,
      `សាលារៀន៖ ${officialSchoolName}`,
      `កាលបរិច្ឆេទ៖ ${computedReport.date}`,
      `--------------------------------`,
      `១. ទិន្នន័យសិស្ស និងវត្តមាន៖`,
      `- សិស្សសរុប៖ ${computedReport.totalStudents} នាក់ (ស្រី ${computedReport.femaleStudents} នាក់)`,
      `- មករៀន៖ ${computedReport.presentCount} នាក់ (${computedReport.attendanceRate}%)`,
      `- មានច្បាប់៖ ${computedReport.excusedCount} នាក់ | ឥតច្បាប់៖ ${computedReport.unexcusedCount} នាក់`,
      `- ចំនួនថ្នាក់បានរាយការណ៍៖ ${computedReport.classesReported} ថ្នាក់`,
      `២. កំណត់ត្រាសៀវភៅអភិបាលកិច្ចប្រចាំថ្ងៃ៖`,
      `- សៀវភៅគណៈគ្រប់គ្រង/នាយក៖ ${computedReport.principalEntries} កំណត់ត្រា`,
      `- សៀវភៅគ្រូបង្រៀន៖ ${computedReport.teacherEntries} កំណត់ត្រា`,
    ];

    if (highlights.trim()) {
      lines.push(`៣. ចំណុចសំខាន់ និងសំណូមពរ៖`);
      lines.push(highlights.trim());
    }

    lines.push(`អ្នករៀបចំ៖ ${generatedByLabel}`);
    return lines.join('\n');
  }, [
    reportTab,
    officialSchoolName,
    schoolProfile.academicYear,
    schoolProfile.district,
    selectedDate,
    computedReport,
    principalBooks,
    teacherBooks,
    masterMetrics.perBookHighlight,
    bookEntriesMap,
    masterNotes,
    highlights,
    generatedByLabel,
  ]);

  const handleCopyTelegram = async () => {
    try {
      await navigator.clipboard.writeText(telegramText);
      setCopied(true);
      setTimeout(() => setCopied(false), 2500);
    } catch {
      // ignore clipboard errors
    }
  };

  const handleArchiveReport = () => {
    onSaveDailyReport({
      date: computedReport.date,
      totalStudents: computedReport.totalStudents,
      femaleStudents: computedReport.femaleStudents,
      presentCount: computedReport.presentCount,
      excusedCount: computedReport.excusedCount,
      unexcusedCount: computedReport.unexcusedCount,
      attendanceRate: computedReport.attendanceRate,
      classesReported: computedReport.classesReported,
      principalEntries: computedReport.principalEntries,
      teacherEntries: computedReport.teacherEntries,
      highlights: highlights.trim() || 'ដំណើរការបង្រៀន និងរៀនប្រព្រឹត្តទៅជាធម្មតា',
      generatedBy: generatedByLabel,
      timestamp: new Date().toLocaleString('km-KH'),
    });
  };

  const ARCHIVE_COLUMNS: AppendixExportColumn[] = [
    { key: 'date', label: 'កាលបរិច្ឆេទ', width: 14, align: 'center' },
    { key: 'totalStudents', label: 'សិស្សសរុប', width: 12, align: 'right' },
    { key: 'femaleStudents', label: 'សិស្សស្រី', width: 12, align: 'right' },
    { key: 'presentCount', label: 'មករៀន', width: 12, align: 'right' },
    { key: 'excusedCount', label: 'មានច្បាប់', width: 12, align: 'right' },
    { key: 'unexcusedCount', label: 'ឥតច្បាប់', width: 12, align: 'right' },
    { key: 'attendanceRate', label: 'អត្រាវត្តមាន (%)', width: 14, align: 'right' },
    { key: 'classesReported', label: 'ចំនួនថ្នាក់', width: 12, align: 'right' },
    { key: 'principalEntries', label: 'កំណត់ត្រានាយក', width: 14, align: 'right' },
    { key: 'teacherEntries', label: 'កំណត់ត្រាគ្រូ', width: 14, align: 'right' },
    { key: 'highlights', label: 'ចំណុចសំខាន់ / សំណូមពរ', width: 32 },
    { key: 'generatedBy', label: 'អ្នករៀបចំ', width: 18 },
  ];

  const handleExportActiveReportExcel = () => {
    if (reportTab === 'master') {
      const cols: AppendixExportColumn[] = [
        { key: 'code', label: 'កូដ', width: 10, align: 'center' },
        { key: 'category', label: 'ប្រភេទសៀវភៅ', width: 18 },
        { key: 'titleKm', label: 'កិច្ចការអភិបាលកិច្ចសាលារៀន (MoEYS ២០២៦)', width: 38 },
        { key: 'highlight', label: 'លទ្ធផលសម្រេចបានផ្ទាល់', width: 36 },
        { key: 'entries', label: 'កំណត់ត្រាសរុប', width: 14, align: 'right' },
      ];
      const allBookRows = [
        ...principalBooks.map((b) => ({
          code: b.code,
          category: 'សៀវភៅគណៈគ្រប់គ្រង/នាយក',
          titleKm: b.titleKm,
          highlight: masterMetrics.perBookHighlight[b.id] || '—',
          entries: (bookEntriesMap[b.id] || []).length,
        })),
        ...teacherBooks.map((b) => ({
          code: b.code,
          category: 'សៀវភៅគ្រូបង្រៀន',
          titleKm: b.titleKm,
          highlight: masterMetrics.perBookHighlight[b.id] || '—',
          entries: (bookEntriesMap[b.id] || []).length,
        })),
      ];
      exportTableToAppendixExcel({
        filename: `របាយការណ៍សរុប_១២សៀវភៅ_MoEYS_${selectedDate}.xlsx`,
        sheetName: 'Master_12Books',
        appendixCode: 'របាយការណ៍សរុប · MoEYS ២០២៦',
        titleKm: 'របាយការណ៍សរុបប្រព័ន្ធអភិបាលកិច្ចសាលារៀនទាំង ១២ សៀវភៅ',
        subtitleKm: `គិតត្រឹមថ្ងៃទី ${selectedDate} · ឆ្នាំសិក្សា ${schoolProfile.academicYear}`,
        schoolTitle,
        schoolProfile,
        metaRows: [
          { label: 'សិស្សកំពុងសិក្សាសរុប', value: `${computedReport.totalStudents} នាក់ (ស្រី ${computedReport.femaleStudents} នាក់)` },
          {
            label: 'អត្រាជាប់តេស្តស្តង់ដា ABC',
            value:
              masterMetrics.p1PassRate !== null
                ? `${masterMetrics.p1PassRate}% (ABC ${masterMetrics.p1TotalABC} · DEF ${masterMetrics.p1TotalDEF})`
                : 'មិនទាន់មានទិន្នន័យ',
          },
          {
            label: 'ពិន្ទុសាលាគំរូ ៥ ស្តង់ដា',
            value: masterMetrics.p2HighestModelScore > 0 ? `${masterMetrics.p2HighestModelScore}` : '—',
          },
          {
            label: 'វិភាគទានសហគមន៍ (គគស/គគថ)',
            value: `${masterMetrics.p3CommunityRiel.toLocaleString('en-US')} ៛`,
          },
          {
            label: 'សេចក្តីសន្និដ្ឋាន និងសំណូមពរ',
            value: masterNotes.trim() || '—',
          },
        ],
        columns: cols,
        rows: allBookRows,
        signatureRoles: [
          'អ្នករៀបចំរបាយការណ៍',
          'បានឃើញ និងឯកភាព (ប្រធាន គគស)',
          'នាយកសាលា',
        ],
      });
      return;
    }

    exportKeyValueFormToAppendixExcel({
      filename: `របាយការណ៍ប្រចាំថ្ងៃ_${computedReport.date}.xlsx`,
      appendixCode: 'ឧបសម្ព័ន្ធ · របាយការណ៍ប្រចាំថ្ងៃ',
      titleKm: 'របាយការណ៍អភិបាលកិច្ច និងវត្តមានសិស្សប្រចាំថ្ងៃ',
      subtitleKm: `កាលបរិច្ឆេទ៖ ${computedReport.date}`,
      schoolTitle,
      schoolProfile,
      fields: [
        { key: 'date', label: 'កាលបរិច្ឆេទរបាយការណ៍', value: computedReport.date },
        { key: 'totalStudents', label: 'សិស្សកំពុងសិក្សាសរុប', value: `${computedReport.totalStudents} នាក់ (ស្រី ${computedReport.femaleStudents} នាក់)` },
        { key: 'presentCount', label: 'សិស្សមករៀន', value: `${computedReport.presentCount} នាក់ (${computedReport.attendanceRate}%)` },
        { key: 'excusedCount', label: 'អវត្តមានមានច្បាប់', value: `${computedReport.excusedCount} នាក់` },
        { key: 'unexcusedCount', label: 'អវត្តមានឥតច្បាប់', value: `${computedReport.unexcusedCount} នាក់` },
        { key: 'classesReported', label: 'ចំនួនថ្នាក់បានស្រង់វត្តមាន', value: `${computedReport.classesReported} ថ្នាក់` },
        { key: 'principalEntries', label: 'កំណត់ត្រាសៀវភៅនាយកប្រចាំថ្ងៃ', value: `${computedReport.principalEntries} កំណត់ត្រា` },
        { key: 'teacherEntries', label: 'កំណត់ត្រាសៀវភៅគ្រូប្រចាំថ្ងៃ', value: `${computedReport.teacherEntries} កំណត់ត្រា` },
        {
          key: 'activeBooks',
          label: 'សៀវភៅដែលបានកត់ត្រាក្នុងថ្ងៃនេះ',
          value:
            computedReport.activeBookSummaries.length > 0
              ? computedReport.activeBookSummaries
                  .map((b) => `${b.code} (${b.countToday})`)
                  .join(', ')
              : '—',
        },
        {
          key: 'highlights',
          label: 'ចំណុចសំខាន់ បញ្ហាប្រឈម និងសំណូមពរប្រចាំថ្ងៃ',
          value: highlights.trim(),
        },
        { key: 'generatedBy', label: 'អ្នករៀបចំរបាយការណ៍', value: generatedByLabel },
      ],
      signatureRoles: ['បានឃើញ និងឯកភាព (នាយកសាលា)', 'អ្នករៀបចំរបាយការណ៍'],
    });
  };

  const handleImportDailyNotesExcel = async (file: File): Promise<string> => {
    const { allRows } = await readExcelFileRows(file);
    const parsed = parseKeyValueFormFromExcelRows(allRows, [
      { key: 'highlights', label: 'ចំណុចសំខាន់ បញ្ហាប្រឈម និងសំណូមពរប្រចាំថ្ងៃ' },
      { key: 'masterNotes', label: 'សេចក្តីសន្និដ្ឋាន និងសំណូមពរ' },
      { key: 'date', label: 'កាលបរិច្ឆេទរបាយការណ៍' },
    ]);
    if (reportTab === 'daily') {
      const note = parsed.highlights || parsed.masterNotes || '';
      if (!note) {
        throw new Error('មិនរកឃើញប្រអប់ «ចំណុចសំខាន់» ក្នុងឯកសារ Excel នេះទេ។');
      }
      setHighlights(note);
      return 'បាននាំចូលចំណុចសំខាន់ប្រចាំថ្ងៃរួចរាល់';
    } else {
      const note = parsed.masterNotes || parsed.highlights || '';
      if (!note) {
        throw new Error('មិនរកឃើញប្រអប់ «សេចក្តីសន្និដ្ឋាន» ក្នុងឯកសារ Excel នេះទេ។');
      }
      setMasterNotes(note);
      return 'បាននាំចូលសេចក្តីសន្និដ្ឋានរួចរាល់';
    }
  };

  const handleExportActiveReportPdf = () => {
    if (reportTab === 'master') {
      const cols: AppendixExportColumn[] = [
        { key: 'code', label: 'កូដ', width: 10, align: 'center' },
        { key: 'titleKm', label: 'កិច្ចការអភិបាលកិច្ចសាលារៀន (២០២៦)', width: 40 },
        { key: 'highlight', label: 'លទ្ធផលសម្រេចបានផ្ទាល់', width: 38 },
        { key: 'entries', label: 'កំណត់ត្រា', width: 12, align: 'right' },
      ];
      exportOfficialAppendixPdf({
        titleKm: 'របាយការណ៍សរុបប្រព័ន្ធអភិបាលកិច្ចសាលារៀនទាំង ១២ សៀវភៅ (MoEYS ២០២៦)',
        subtitleKm: `បូកសរុបដោយស្វ័យប្រវត្តិ · គិតត្រឹមថ្ងៃទី ${selectedDate}`,
        appendixCode: 'របាយការណ៍សរុប · ១២ សៀវភៅ',
        schoolTitle,
        schoolProfile,
        orientation: 'portrait',
        dateText: selectedDate,
        kpis: [
          { label: 'សិស្សកំពុងសិក្សាសរុប', value: `${computedReport.totalStudents} (ស្រី ${computedReport.femaleStudents})` },
          { label: 'អត្រាជាប់តេស្ត ABC', value: masterMetrics.p1PassRate !== null ? `${masterMetrics.p1PassRate}%` : '—' },
          { label: 'ពិន្ទុសាលាគំរូ ៥ ស្តង់ដា', value: masterMetrics.p2HighestModelScore > 0 ? `${masterMetrics.p2HighestModelScore}` : '—' },
          { label: 'វិភាគទានសហគមន៍', value: `${masterMetrics.p3CommunityRiel.toLocaleString('en-US')} ៛` },
        ],
        sections: [
          {
            heading: '១. លទ្ធផលអនុវត្តសៀវភៅគណៈគ្រប់គ្រង / នាយកសាលា ទាំង ៦ (ន-០១ ដល់ ន-០៦)',
            kind: 'table',
            columns: cols,
            rows: principalBooks.map((b) => ({
              code: b.code,
              titleKm: b.titleKm,
              highlight: masterMetrics.perBookHighlight[b.id] || '—',
              entries: (bookEntriesMap[b.id] || []).length,
            })),
          },
          {
            heading: '២. លទ្ធផលអនុវត្តសៀវភៅគ្រូបង្រៀន ទាំង ៦ (គ-០១ ដល់ គ-០៦)',
            kind: 'table',
            columns: cols,
            rows: teacherBooks.map((b) => ({
              code: b.code,
              titleKm: b.titleKm,
              highlight: masterMetrics.perBookHighlight[b.id] || '—',
              entries: (bookEntriesMap[b.id] || []).length,
            })),
          },
          {
            heading: '៣. សេចក្តីសន្និដ្ឋាន បញ្ហាប្រឈម និងទិសដៅអាទិភាពបន្ទាប់',
            kind: 'text',
            text:
              masterNotes.trim() ||
              'សាលារៀនបន្តពង្រឹងអភិបាលកិច្ចតាមសៀវភៅទាំង ១២ និងជំរុញការចូលរួមរបស់សហគមន៍។',
          },
        ],
        signatureRoles: [
          `អ្នករៀបចំរបាយការណ៍ (${generatedByLabel})`,
          `ប្រធាន គគស (${schoolProfile.smcChairName || '....................'})`,
          `នាយកសាលា (${schoolProfile.principalName || '....................'})`,
        ],
      });
      return;
    }

    exportOfficialAppendixPdf({
      titleKm: 'របាយការណ៍អភិបាលកិច្ច និងវត្តមានសិស្សប្រចាំថ្ងៃ',
      subtitleKm: `កាលបរិច្ឆេទ៖ ${computedReport.date}`,
      appendixCode: 'ឧបសម្ព័ន្ធ · របាយការណ៍ប្រចាំថ្ងៃ',
      schoolTitle,
      schoolProfile,
      orientation: 'portrait',
      dateText: computedReport.date,
      kpis: [
        { label: 'សិស្សកំពុងសិក្សា', value: `${computedReport.totalStudents} (ស្រី ${computedReport.femaleStudents})` },
        { label: 'មករៀន', value: `${computedReport.presentCount} (${computedReport.attendanceRate}%)` },
        { label: 'មានច្បាប់ / ឥតច្បាប់', value: `${computedReport.excusedCount} / ${computedReport.unexcusedCount}` },
        { label: 'កំណត់ត្រានាយក / គ្រូ', value: `${computedReport.principalEntries} / ${computedReport.teacherEntries}` },
      ],
      sections: [
        ...(computedReport.absenteesList.length > 0
          ? [
              {
                heading: `១. បញ្ជីសិស្សអវត្តមានថ្ងៃទី ${computedReport.date} (${computedReport.absenteesList.length} នាក់)`,
                kind: 'table' as const,
                columns: [
                  { key: 'studentId', label: 'អត្តលេខ', width: 14 },
                  { key: 'studentName', label: 'ឈ្មោះសិស្ស', width: 26 },
                  { key: 'gradeClass', label: 'ថ្នាក់', width: 12, align: 'center' as const },
                  { key: 'status', label: 'ស្ថានភាព', width: 16, align: 'center' as const },
                  { key: 'reason', label: 'មូលហេតុ', width: 32 },
                ],
                rows: computedReport.absenteesList.map((a) => ({
                  studentId: a.studentId,
                  studentName: a.studentName,
                  gradeClass: a.gradeClass,
                  status: a.status,
                  reason: a.reason || '—',
                })),
              },
            ]
          : []),
        {
          heading: '២. សកម្មភាពកំណត់ត្រាសៀវភៅអភិបាលកិច្ចប្រចាំថ្ងៃ',
          kind: 'table',
          columns: [
            { key: 'code', label: 'កូដសៀវភៅ', width: 14, align: 'center' },
            { key: 'titleKm', label: 'ឈ្មោះសៀវភៅអភិបាលកិច្ច', width: 66 },
            { key: 'countToday', label: 'កំណត់ត្រាថ្ងៃនេះ', width: 20, align: 'right' },
          ],
          rows:
            computedReport.activeBookSummaries.length > 0
              ? computedReport.activeBookSummaries.map((b) => ({
                  code: b.code,
                  titleKm: b.titleKm,
                  countToday: b.countToday,
                }))
              : [{ code: '—', titleKm: 'មិនទាន់មានកំណត់ត្រាក្នុងសៀវភៅអភិបាលកិច្ចសម្រាប់ថ្ងៃនេះទេ', countToday: 0 }],
        },
        {
          heading: '៣. ចំណុចសំខាន់ បញ្ហាប្រឈម និងសំណូមពរប្រចាំថ្ងៃ',
          kind: 'text',
          text: highlights.trim() || 'ដំណើរការបង្រៀន និងរៀនប្រព្រឹត្តទៅជាធម្មតា។',
        },
      ],
      signatureRoles: [
        `បានឃើញ និងឯកភាព · នាយកសាលា (${schoolProfile.principalName || '....................'})`,
        `អ្នករៀបចំរបាយការណ៍ (${generatedByLabel})`,
      ],
    });
  };

  const handleExportArchiveExcel = () => {
    const today = new Date().toISOString().slice(0, 10);
    exportTableToAppendixExcel({
      filename: `បណ្ណសាររបាយការណ៍ប្រចាំថ្ងៃ_${today}.xlsx`,
      sheetName: 'Daily_Reports',
      appendixCode: 'ឧបសម្ព័ន្ធ · បណ្ណសាររបាយការណ៍ប្រចាំថ្ងៃ',
      titleKm: 'បញ្ជីបណ្ណសាររបាយការណ៍អភិបាលកិច្ច និងវត្តមានប្រចាំថ្ងៃ',
      schoolTitle,
      schoolProfile,
      columns: ARCHIVE_COLUMNS,
      rows: dailyReports.map((r) => ({
        date: r.date,
        totalStudents: r.totalStudents,
        femaleStudents: r.femaleStudents,
        presentCount: r.presentCount,
        excusedCount: r.excusedCount,
        unexcusedCount: r.unexcusedCount,
        attendanceRate: r.attendanceRate,
        classesReported: r.classesReported,
        principalEntries: r.principalEntries,
        teacherEntries: r.teacherEntries,
        highlights: r.highlights,
        generatedBy: r.generatedBy,
      })),
    });
  };

  const handleExportArchivePdf = () => {
    exportOfficialAppendixPdf({
      titleKm: 'បញ្ជីបណ្ណសាររបាយការណ៍អភិបាលកិច្ច និងវត្តមានប្រចាំថ្ងៃ',
      appendixCode: 'ឧបសម្ព័ន្ធ · Daily_Reports',
      schoolTitle,
      schoolProfile,
      orientation: 'landscape',
      sections: [
        {
          heading: `បញ្ជីរបាយការណ៍ដែលបានរក្សាទុក (${dailyReports.length} ថ្ងៃ)`,
          kind: 'table',
          columns: ARCHIVE_COLUMNS,
          rows: dailyReports.map((r) => ({
            date: r.date,
            totalStudents: r.totalStudents,
            femaleStudents: r.femaleStudents,
            presentCount: r.presentCount,
            excusedCount: r.excusedCount,
            unexcusedCount: r.unexcusedCount,
            attendanceRate: `${r.attendanceRate}%`,
            classesReported: r.classesReported,
            principalEntries: r.principalEntries,
            teacherEntries: r.teacherEntries,
            highlights: r.highlights,
            generatedBy: r.generatedBy,
          })),
        },
      ],
    });
  };

  return (
    <div className="space-y-6">
      {/* Sub-Navigation between Daily Report & Master 12-Book MoEYS 2026 Report */}
      <div className="no-print bg-white border border-slate-200 rounded-xl p-4 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={() => setReportTab('daily')}
            className={`px-3.5 py-2 text-xs sm:text-sm font-medium rounded-lg inline-flex items-center gap-2 transition-colors cursor-pointer ${
              reportTab === 'daily'
                ? 'bg-blue-900 text-white'
                : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
            }`}
          >
            <ClipboardList className="w-4 h-4" />
            <span>របាយការណ៍ប្រចាំថ្ងៃ (Daily)</span>
          </button>
          <button
            type="button"
            onClick={() => setReportTab('master')}
            className={`px-3.5 py-2 text-xs sm:text-sm font-medium rounded-lg inline-flex items-center gap-2 transition-colors cursor-pointer ${
              reportTab === 'master'
                ? 'bg-blue-900 text-white'
                : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
            }`}
          >
            <FileBarChart2 className="w-4 h-4" />
            <span>របាយការណ៍សរុបប្រព័ន្ធទាំង ១២ សៀវភៅ (MoEYS ២០២៦)</span>
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          {reportTab === 'daily' && (
            <div className="flex items-center gap-2 border border-slate-300 rounded-lg px-3 py-1.5 bg-white">
              <Calendar className="w-4 h-4 text-slate-500" />
              <input
                type="date"
                value={selectedDate}
                onChange={(e) => onChangeDate(e.target.value)}
                aria-label="កាលបរិច្ឆេទរបាយការណ៍"
                className="text-sm font-mono text-slate-800 focus:outline-none"
              />
            </div>
          )}

          <button
            type="button"
            onClick={handleCopyTelegram}
            className="px-3.5 py-2 text-xs sm:text-sm font-medium text-slate-700 bg-white border border-slate-300 hover:bg-slate-50 rounded-lg transition-colors flex items-center gap-2 whitespace-nowrap cursor-pointer"
          >
            {copied ? <Check className="w-4 h-4 text-emerald-700" /> : <Copy className="w-4 h-4" />}
            <span>{copied ? 'បានចម្លងរួចរាល់' : 'ចម្លងសម្រាប់ Telegram'}</span>
          </button>

          <ExcelPdfToolbar
            compact
            onExportExcel={handleExportActiveReportExcel}
            onImportExcel={handleImportDailyNotesExcel}
            onExportPdf={handleExportActiveReportPdf}
            importLabel="នាំចូលកំណត់សម្គាល់ Excel"
          />

          {reportTab === 'daily' &&
            (hasReportsTab ? (
              <button
                type="button"
                onClick={handleArchiveReport}
                className="px-4 py-2 text-xs sm:text-sm font-medium text-white bg-blue-900 hover:bg-blue-800 rounded-lg transition-colors flex items-center gap-2 whitespace-nowrap cursor-pointer"
              >
                <Save className="w-4 h-4" />
                <span>រក្សាទុកចូល Google Sheet</span>
              </button>
            ) : (
              <button
                type="button"
                onClick={onInitializeMissingTabs}
                className="px-4 py-2 text-xs sm:text-sm font-medium text-white bg-amber-700 hover:bg-amber-800 rounded-lg transition-colors whitespace-nowrap cursor-pointer"
              >
                បង្កើត Tab Daily_Reports
              </button>
            ))}
        </div>
      </div>

      {/* TAB 2: Consolidated Master 12-Book MoEYS 2026 Governance Report */}
      {reportTab === 'master' ? (
        <div className="print-container bg-white border border-slate-200 rounded-xl p-6 sm:p-8 max-w-5xl mx-auto space-y-6">
          <div className="text-center pb-5 border-b border-slate-200">
            <p className="text-sm font-bold text-slate-900">ព្រះរាជាណាចក្រកម្ពុជា</p>
            <p className="text-xs font-medium text-slate-700 mt-0.5">ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
            <div className="mt-3 text-left sm:text-center text-xs text-slate-600 space-y-0.5">
              <p className="font-semibold text-slate-800">{schoolProfile.province}</p>
              <p>{schoolProfile.district}</p>
              <p className="font-semibold text-blue-900">
                {officialSchoolName} · ឆ្នាំសិក្សា {schoolProfile.academicYear}
              </p>
            </div>
            <h2 className="text-lg sm:text-xl font-bold text-slate-900 mt-4">
              របាយការណ៍សរុបប្រព័ន្ធអភិបាលកិច្ចសាលារៀនទាំង ១២ សៀវភៅ (MoEYS ២០២៦)
            </h2>
            <p className="text-xs text-slate-500 mt-1">
              បូកសរុបដោយស្វ័យប្រវត្តិពី Google Sheets · គិតត្រឹមថ្ងៃទី{' '}
              <span className="font-mono font-semibold text-slate-800">{selectedDate}</span>
            </p>
          </div>

          {/* Executive 4-Card Summary */}
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3 text-sm">
            <div className="border border-slate-200 rounded-lg p-3.5 bg-slate-50/50">
              <p className="text-xs text-slate-500">សិស្សកំពុងសិក្សាសរុប</p>
              <p className="text-xl font-bold font-mono tabular-nums text-slate-900 mt-1">
                {computedReport.totalStudents}
              </p>
              <p className="text-xs text-slate-500 mt-0.5">ស្រី {computedReport.femaleStudents} នាក់</p>
            </div>
            <div className="border border-slate-200 rounded-lg p-3.5 bg-slate-50/50">
              <p className="text-xs text-slate-500">អត្រាជាប់តេស្តស្តង់ដា ABC</p>
              <p className="text-xl font-bold font-mono tabular-nums text-blue-950 mt-1">
                {masterMetrics.p1PassRate !== null ? `${masterMetrics.p1PassRate}%` : '—'}
              </p>
              <p className="text-xs text-slate-500 mt-0.5">
                ABC {masterMetrics.p1TotalABC} · DEF {masterMetrics.p1TotalDEF}
              </p>
            </div>
            <div className="border border-slate-200 rounded-lg p-3.5 bg-slate-50/50">
              <p className="text-xs text-slate-500">ពិន្ទុសាលាគំរូ ៥ ស្តង់ដា</p>
              <p className="text-xl font-bold font-mono tabular-nums text-emerald-800 mt-1">
                {masterMetrics.p2HighestModelScore > 0 ? masterMetrics.p2HighestModelScore : '—'}
              </p>
              <p className="text-xs text-slate-500 mt-0.5">កម្រិតជាប់ ≥ ២៤៦/២៤៩</p>
            </div>
            <div className="border border-slate-200 rounded-lg p-3.5 bg-slate-50/50">
              <p className="text-xs text-slate-500">វិភាគទានសហគមន៍ (គគស/គគថ)</p>
              <p className="text-xl font-bold font-mono tabular-nums text-slate-900 mt-1">
                {masterMetrics.p3CommunityRiel.toLocaleString('en-US')} ៛
              </p>
              <p className="text-xs text-slate-500 mt-0.5">
                ជួយសិស្សលំបាក {masterMetrics.p3StudentsHelped + masterMetrics.t2VulnerableHelped} នាក់
              </p>
            </div>
          </div>

          {/* Section 1: 6 Principal Governance Books Table */}
          <div>
            <h3 className="text-sm font-bold text-slate-900 mb-2.5">
              ១. លទ្ធផលអនុវត្តសៀវភៅគណៈគ្រប់គ្រង / នាយកសាលា ទាំង ៦ (ន-០១ ដល់ ន-០៦)
            </h3>
            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full text-left border-collapse text-xs sm:text-sm">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200 text-xs font-semibold text-slate-700">
                    <th className="py-2.5 px-3 whitespace-nowrap">កូដ</th>
                    <th className="py-2.5 px-3">កិច្ចការអភិបាលកិច្ចគណៈគ្រប់គ្រង (២០២៦)</th>
                    <th className="py-2.5 px-3 whitespace-nowrap">លទ្ធផលសម្រេចបានផ្ទាល់</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">កំណត់ត្រា</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {principalBooks.map((b) => (
                    <tr key={b.id}>
                      <td className="py-2.5 px-3 font-mono font-semibold text-blue-900 whitespace-nowrap">
                        {b.code}
                      </td>
                      <td className="py-2.5 px-3 font-medium text-slate-900">{b.titleKm}</td>
                      <td className="py-2.5 px-3 text-xs text-slate-700">
                        {masterMetrics.perBookHighlight[b.id] || '—'}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono tabular-nums font-semibold text-slate-900">
                        {(bookEntriesMap[b.id] || []).length}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>

          {/* Section 2: 6 Teacher Governance Books Table */}
          <div>
            <h3 className="text-sm font-bold text-slate-900 mb-2.5">
              ២. លទ្ធផលអនុវត្តសៀវភៅគ្រូបង្រៀន ទាំង ៦ (គ-០១ ដល់ គ-០៦)
            </h3>
            <div className="overflow-x-auto border border-slate-200 rounded-lg">
              <table className="w-full text-left border-collapse text-xs sm:text-sm">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200 text-xs font-semibold text-slate-700">
                    <th className="py-2.5 px-3 whitespace-nowrap">កូដ</th>
                    <th className="py-2.5 px-3">កិច្ចការអភិបាលកិច្ចគ្រូបង្រៀន (២០២៦)</th>
                    <th className="py-2.5 px-3 whitespace-nowrap">លទ្ធផលសម្រេចបានផ្ទាល់</th>
                    <th className="py-2.5 px-3 text-right whitespace-nowrap">កំណត់ត្រា</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {teacherBooks.map((b) => (
                    <tr key={b.id}>
                      <td className="py-2.5 px-3 font-mono font-semibold text-emerald-800 whitespace-nowrap">
                        {b.code}
                      </td>
                      <td className="py-2.5 px-3 font-medium text-slate-900">{b.titleKm}</td>
                      <td className="py-2.5 px-3 text-xs text-slate-700">
                        {masterMetrics.perBookHighlight[b.id] || '—'}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono tabular-nums font-semibold text-slate-900">
                        {(bookEntriesMap[b.id] || []).length}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>

          {/* Section 3: Principal Conclusion & Next Priorities */}
          <div>
            <label
              htmlFor="master-report-notes"
              className="block text-sm font-bold text-slate-900 mb-2"
            >
              ៣. សេចក្តីសន្និដ្ឋាន បញ្ហាប្រឈម និងទិសដៅអាទិភាពបន្ទាប់
            </label>
            <textarea
              id="master-report-notes"
              rows={3}
              value={masterNotes}
              onChange={(e) => setMasterNotes(e.target.value)}
              placeholder="កត់ត្រាការវាយតម្លៃរួម បញ្ហាប្រឈម និងសំណូមពរជូនការិយាល័យអប់រំ យុវជន និងកីឡា ក្រុង/ស្រុក/ខណ្ឌ..."
              className="w-full px-3.5 py-2.5 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
            />
          </div>

          {/* Official Signature Block */}
          <div className="pt-6 border-t border-slate-200 grid grid-cols-1 sm:grid-cols-3 gap-6 text-center text-xs text-slate-700">
            <div>
              <p className="font-semibold text-slate-900">អ្នករៀបចំរបាយការណ៍</p>
              <p className="text-slate-500 mt-10">{generatedByLabel}</p>
            </div>
            <div>
              <p className="font-semibold text-slate-900">បានឃើញ និងឯកភាព · ប្រធាន គគស</p>
              <p className="text-slate-500 mt-10">
                {schoolProfile.smcChairName || '....................................'}
              </p>
            </div>
            <div>
              <p className="font-semibold text-slate-900">នាយកសាលា</p>
              <p className="text-slate-500 mt-10">
                {schoolProfile.principalName || '....................................'}
              </p>
            </div>
          </div>
        </div>
      ) : (
        <>
          {/* TAB 1: Printable Official Daily Report Document */}
          <div className="print-container bg-white border border-slate-200 rounded-xl p-8 max-w-4xl mx-auto">
            <div className="text-center pb-6 border-b border-slate-200">
              <p className="text-sm font-bold text-slate-900">ព្រះរាជាណាចក្រកម្ពុជា</p>
              <p className="text-xs font-medium text-slate-700 mt-0.5">ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
              <p className="text-xs text-slate-600 mt-2">
                {schoolProfile.province} · {schoolProfile.district}
              </p>
              <h2 className="text-xl font-bold text-slate-900 mt-3">
                របាយការណ៍អភិបាលកិច្ច និងវត្តមានសិស្សប្រចាំថ្ងៃ
              </h2>
              <p className="text-xs text-slate-600 mt-1">
                {officialSchoolName} · ឆ្នាំសិក្សា {schoolProfile.academicYear} · កាលបរិច្ឆេទ៖{' '}
                <span className="font-mono font-semibold text-slate-900">{computedReport.date}</span>
              </p>
            </div>

            {/* Section 1: Automated Attendance Summary */}
            <div className="mt-6">
              <h3 className="text-sm font-bold text-slate-900 mb-3">
                ១. ស្ថិតិសិស្ស និងវត្តមានប្រចាំថ្ងៃ
              </h3>
              <div className="grid grid-cols-2 sm:grid-cols-3 gap-4 border border-slate-200 rounded-lg p-4 text-sm">
                <div>
                  <p className="text-xs text-slate-500">សិស្សកំពុងសិក្សាសរុប</p>
                  <p className="font-mono font-bold tabular-nums text-lg text-slate-900 mt-0.5">
                    {computedReport.totalStudents}{' '}
                    <span className="text-xs font-normal text-slate-500">
                      (ស្រី {computedReport.femaleStudents})
                    </span>
                  </p>
                </div>
                <div>
                  <p className="text-xs text-slate-500">សិស្សមករៀន</p>
                  <p className="font-mono font-bold tabular-nums text-lg text-emerald-700 mt-0.5">
                    {computedReport.presentCount} ({computedReport.attendanceRate}%)
                  </p>
                </div>
                <div>
                  <p className="text-xs text-slate-500">អវត្តមាន (ច្បាប់ / ឥតច្បាប់)</p>
                  <p className="font-mono font-bold tabular-nums text-lg text-slate-900 mt-0.5">
                    <span className="text-amber-700">{computedReport.excusedCount}</span> /{' '}
                    <span className="text-red-700">{computedReport.unexcusedCount}</span>
                  </p>
                </div>
              </div>
            </div>

            {/* Section 2: Governance Books Logged Today */}
            <div className="mt-6">
              <h3 className="text-sm font-bold text-slate-900 mb-3">
                ២. សកម្មភាពកំណត់ត្រាសៀវភៅអភិបាលកិច្ចប្រចាំថ្ងៃ (នាយក ៦ និងគ្រូ ៦)
              </h3>
              <div className="text-sm text-slate-700 border border-slate-200 rounded-lg p-4">
                <div className="flex flex-wrap items-center gap-x-6 gap-y-2 text-xs text-slate-600 mb-3">
                  <span>
                    សៀវភៅគណៈគ្រប់គ្រង/នាយក៖{' '}
                    <strong className="font-mono tabular-nums text-slate-900">
                      {computedReport.principalEntries}
                    </strong>{' '}
                    កំណត់ត្រា
                  </span>
                  <span>
                    សៀវភៅគ្រូបង្រៀន៖{' '}
                    <strong className="font-mono tabular-nums text-slate-900">
                      {computedReport.teacherEntries}
                    </strong>{' '}
                    កំណត់ត្រា
                  </span>
                  <span>
                    ថ្នាក់បានស្រង់វត្តមាន៖{' '}
                    <strong className="font-mono tabular-nums text-slate-900">
                      {computedReport.classesReported}
                    </strong>{' '}
                    ថ្នាក់
                  </span>
                </div>

                {computedReport.activeBookSummaries.length > 0 ? (
                  <ul className="divide-y divide-slate-100 text-xs">
                    {computedReport.activeBookSummaries.map((item) => (
                      <li key={item.code} className="py-2 flex items-center justify-between gap-4">
                        <span>
                          <span className="font-mono font-semibold text-blue-900 mr-2">
                            {item.code}
                          </span>
                          {item.titleKm}
                        </span>
                        <span className="font-mono tabular-nums text-slate-700">
                          {item.countToday} កំណត់ត្រា
                        </span>
                      </li>
                    ))}
                  </ul>
                ) : (
                  <p className="text-xs text-slate-500">
                    មិនទាន់មានកំណត់ត្រាក្នុងសៀវភៅអភិបាលកិច្ចសម្រាប់ថ្ងៃទី {selectedDate} នៅឡើយទេ។
                  </p>
                )}
              </div>
            </div>

            {/* Section 3: Highlights & Action Notes */}
            <div className="mt-6">
              <label
                htmlFor="daily-report-highlights"
                className="block text-sm font-bold text-slate-900 mb-2"
              >
                ៣. ចំណុចសំខាន់ បញ្ហាប្រឈម និងសំណូមពរប្រចាំថ្ងៃ
              </label>
              <textarea
                id="daily-report-highlights"
                rows={3}
                value={highlights}
                onChange={(e) => setHighlights(e.target.value)}
                placeholder="សរសេរចំណុចសំខាន់ ការតាមដានសិស្សអវត្តមាន ឬសំណូមពរជូនគណៈគ្រប់គ្រង..."
                className="w-full px-3.5 py-2.5 text-sm border border-slate-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-blue-700"
              />
            </div>

            <div className="mt-8 pt-6 border-t border-slate-200 flex flex-wrap items-center justify-between gap-4 text-xs text-slate-500">
              <span>រៀបចំដោយ៖ {generatedByLabel}</span>
              <span>
                នាយកសាលា៖ {schoolProfile.principalName || '........................'}
              </span>
              <span>ប្រភព៖ Google Sheets</span>
            </div>
          </div>

          {/* Historical Daily Reports Archive */}
          <div className="no-print bg-white border border-slate-200 rounded-xl overflow-hidden">
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between gap-4">
              <div>
                <h3 className="text-base font-semibold text-slate-900">
                  បណ្ណសាររបាយការណ៍ប្រចាំថ្ងៃ (Daily_Reports)
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  របាយការណ៍ដែលបានរក្សាទុកទាំងអស់នៅក្នុង Google Sheet
                </p>
              </div>
              <ExcelPdfToolbar
                compact
                onExportExcel={handleExportArchiveExcel}
                onExportPdf={handleExportArchivePdf}
              />
            </div>

            {dailyReports.length === 0 ? (
              <div className="p-10 text-center">
                <FileText className="w-9 h-9 text-slate-300 mx-auto mb-2" />
                <p className="text-sm font-medium text-slate-700">
                  មិនទាន់មានរបាយការណ៍ប្រចាំថ្ងៃត្រូវបានរក្សាទុកនៅឡើយទេ
                </p>
                <p className="text-xs text-slate-500 mt-1">
                  ចុច «រក្សាទុកចូល Google Sheet» ខាងលើ ដើម្បីចាប់ផ្តើមកត់ត្រាប្រវត្តិរបាយការណ៍ប្រចាំថ្ងៃ។
                </p>
              </div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                      <th className="py-3 px-4 whitespace-nowrap">កាលបរិច្ឆេទ</th>
                      <th className="py-3 px-4 text-right whitespace-nowrap">សិស្សសរុប</th>
                      <th className="py-3 px-4 text-right whitespace-nowrap">មករៀន</th>
                      <th className="py-3 px-4 text-right whitespace-nowrap">អវត្តមាន</th>
                      <th className="py-3 px-4 text-right whitespace-nowrap">អត្រា (%)</th>
                      <th className="py-3 px-4 text-right whitespace-nowrap">នាយក / គ្រូ</th>
                      <th className="py-3 px-4">ចំណុចសំខាន់</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {dailyReports.map((rep) => (
                      <tr key={rep.rowNumber} className="hover:bg-slate-50">
                        <td className="py-2.5 px-4 font-mono text-xs tabular-nums font-medium text-slate-900 whitespace-nowrap">
                          {rep.date}
                        </td>
                        <td className="py-2.5 px-4 text-right font-mono tabular-nums text-slate-700">
                          {rep.totalStudents}
                        </td>
                        <td className="py-2.5 px-4 text-right font-mono tabular-nums text-emerald-700">
                          {rep.presentCount}
                        </td>
                        <td className="py-2.5 px-4 text-right font-mono tabular-nums text-red-700">
                          {rep.excusedCount + rep.unexcusedCount}
                        </td>
                        <td className="py-2.5 px-4 text-right font-mono tabular-nums font-semibold text-blue-900">
                          {rep.attendanceRate}%
                        </td>
                        <td className="py-2.5 px-4 text-right font-mono tabular-nums text-xs text-slate-600 whitespace-nowrap">
                          {rep.principalEntries} / {rep.teacherEntries}
                        </td>
                        <td className="py-2.5 px-4 text-xs text-slate-700 max-w-xs truncate">
                          {rep.highlights}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </>
      )}
    </div>
  );
};
