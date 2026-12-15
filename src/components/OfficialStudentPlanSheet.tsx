import React, { useEffect, useMemo, useState } from 'react';
import {
  ChevronLeft,
  ChevronRight,
  ExternalLink,
  FileSpreadsheet,
  Printer,
  RotateCcw,
} from 'lucide-react';
import { SchoolProfile } from '../types/governance';
import { MoeysGradeLetter, StudentPlanDraft } from '../services/studentPlanGenerator';
import {
  GRADE_7_KHMER_COMPETENCIES,
  GRADE_7_MATH_GRADE_COLS,
  GRADE_7_QUARTERS,
  OFFICIAL_SCALE_100_TEXT,
  OFFICIAL_SCALE_50_TEXT,
  StudentPlanFormState,
  StudentPlanTemplateType,
  buildBlankStudentPlanFormState,
  buildStudentPlanFormState,
  clearSavedStudentPlanForm,
  detectStudentPlanTemplateType,
  exportOfficialStudentPlanExcel,
  exportOfficialStudentPlanPdf,
  getMonthsForTemplate,
  getTemplateTitleKm,
  inferGradeFromCellText,
  saveStudentPlanForm,
} from '../services/studentPlanTemplate';

interface OfficialStudentPlanSheetProps {
  plan: StudentPlanDraft | null;
  templateTypeOverride?: StudentPlanTemplateType | 'auto';
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  studentIndex?: number;
  totalStudents?: number;
  onPrevStudent?: () => void;
  onNextStudent?: () => void;
  onTemplateTypeChange?: (type: StudentPlanTemplateType) => void;
}

function getGradeInputColor(grade: MoeysGradeLetter): string {
  if (grade === 'E' || grade === 'F') return 'text-rose-700 font-semibold';
  if (grade === 'D') return 'text-amber-700 font-semibold';
  if (grade === 'A' || grade === 'B' || grade === 'C') return 'text-emerald-700 font-semibold';
  return 'text-slate-800';
}

export const OfficialStudentPlanSheet: React.FC<OfficialStudentPlanSheetProps> = ({
  plan,
  templateTypeOverride = 'auto',
  schoolTitle,
  schoolProfile,
  studentIndex,
  totalStudents,
  onPrevStudent,
  onNextStudent,
  onTemplateTypeChange,
}) => {
  const autoDetectedType: StudentPlanTemplateType = useMemo(
    () => (plan ? detectStudentPlanTemplateType(plan.gradeClass) : 'grade8_12'),
    [plan]
  );

  const [localTemplateType, setLocalTemplateType] = useState<StudentPlanTemplateType>(
    templateTypeOverride === 'auto' ? autoDetectedType : templateTypeOverride
  );

  // Sync active template type whenever parent override or selected student changes
  useEffect(() => {
    if (templateTypeOverride === 'auto') {
      setLocalTemplateType(autoDetectedType);
    } else {
      setLocalTemplateType(templateTypeOverride);
    }
  }, [templateTypeOverride, autoDetectedType]);

  const storageKey = useMemo(() => {
    if (!plan) return `blank_sample_${localTemplateType}`;
    return `${plan.studentId4 || plan.key}_${localTemplateType}`;
  }, [plan, localTemplateType]);

  const [formState, setFormState] = useState<StudentPlanFormState>(() =>
    plan
      ? buildStudentPlanFormState({
          plan,
          templateTypeOverride: localTemplateType,
          schoolTitle,
          schoolProfile,
        })
      : buildBlankStudentPlanFormState({
          templateType: localTemplateType,
          schoolTitle,
          schoolProfile,
        })
  );

  const [savedNotice, setSavedNotice] = useState<string | null>(null);

  // Re-hydrate form state whenever selected student, template type, or school context changes
  useEffect(() => {
    const nextState = plan
      ? buildStudentPlanFormState({
          plan,
          templateTypeOverride: localTemplateType,
          schoolTitle,
          schoolProfile,
        })
      : buildBlankStudentPlanFormState({
          templateType: localTemplateType,
          schoolTitle,
          schoolProfile,
        });
    setFormState(nextState);
    setSavedNotice(null);
  }, [plan, localTemplateType, schoolTitle, schoolProfile]);

  const months = useMemo(() => getMonthsForTemplate(localTemplateType), [localTemplateType]);

  const commitFormState = (updater: (prev: StudentPlanFormState) => StudentPlanFormState) => {
    setFormState((prev) => {
      const next = updater(prev);
      saveStudentPlanForm(storageKey, next);
      return next;
    });
    const now = new Date();
    const hh = String(now.getHours()).padStart(2, '0');
    const mm = String(now.getMinutes()).padStart(2, '0');
    setSavedNotice(`រក្សាទុកស្វ័យប្រវត្តិ ${hh}:${mm}`);
  };

  const handleHeaderFieldChange = (
    field: keyof Omit<
      StudentPlanFormState,
      'rows' | 'templateType' | 'grade7KhmerDiag' | 'grade7MathDiag'
    >,
    value: string
  ) => {
    commitFormState((prev) => ({ ...prev, [field]: value }));
  };

  const handleKhmerDiagFieldChange = (
    levelKm: string,
    field: 'letters' | 'phonics' | 'vocab' | 'fluency' | 'comprehension' | 'baselineScore',
    value: string
  ) => {
    commitFormState((prev) => ({
      ...prev,
      grade7KhmerDiag: prev.grade7KhmerDiag.map((r) =>
        r.levelKm === levelKm ? { ...r, [field]: value } : r
      ),
    }));
  };

  const handleKhmerDiagPeriodChange = (
    levelKm: string,
    period: 'q1' | 'q2' | 'q3' | 'q4' | 'endYear',
    part: 'plan' | 'actual',
    value: string
  ) => {
    commitFormState((prev) => ({
      ...prev,
      grade7KhmerDiag: prev.grade7KhmerDiag.map((r) =>
        r.levelKm === levelKm
          ? { ...r, [period]: { ...r[period], [part]: value } }
          : r
      ),
    }));
  };

  const handleMathDiagFieldChange = (
    levelKm: string,
    field: 'gradeA' | 'gradeB' | 'gradeC' | 'gradeD' | 'gradeE' | 'gradeF',
    value: string
  ) => {
    commitFormState((prev) => ({
      ...prev,
      grade7MathDiag: prev.grade7MathDiag.map((r) =>
        r.levelKm === levelKm ? { ...r, [field]: value } : r
      ),
    }));
  };

  const handleMathDiagPeriodChange = (
    levelKm: string,
    period: 'q1' | 'q2' | 'q3' | 'q4' | 'endYear',
    part: 'plan' | 'actual',
    value: string
  ) => {
    commitFormState((prev) => ({
      ...prev,
      grade7MathDiag: prev.grade7MathDiag.map((r) =>
        r.levelKm === levelKm
          ? { ...r, [period]: { ...r[period], [part]: value } }
          : r
      ),
    }));
  };

  const handleRowFieldChange = (
    subjectId: string,
    field: 'baseline' | 'endPlan' | 'endActual',
    value: string
  ) => {
    commitFormState((prev) => ({
      ...prev,
      rows: prev.rows.map((r) => {
        if (r.subjectId !== subjectId) return r;
        const nextRow = { ...r, [field]: value };
        if (field === 'baseline') {
          nextRow.baselineGrade = inferGradeFromCellText(value, r.maxScore);
        }
        return nextRow;
      }),
    }));
  };

  const handleMonthCellChange = (
    subjectId: string,
    monthKey: string,
    part: 'plan' | 'actual',
    value: string
  ) => {
    commitFormState((prev) => ({
      ...prev,
      rows: prev.rows.map((r) => {
        if (r.subjectId !== subjectId) return r;
        const currentCell = r.months[monthKey] || { plan: '', actual: '' };
        return {
          ...r,
          months: {
            ...r.months,
            [monthKey]: {
              ...currentCell,
              [part]: value,
            },
          },
        };
      }),
    }));
  };

  const handleSwitchTemplate = (type: StudentPlanTemplateType) => {
    setLocalTemplateType(type);
    if (onTemplateTypeChange) {
      onTemplateTypeChange(type);
    }
  };

  const handleResetToSource = () => {
    clearSavedStudentPlanForm(storageKey);
    const fresh = plan
      ? buildStudentPlanFormState({
          plan,
          templateTypeOverride: localTemplateType,
          schoolTitle,
          schoolProfile,
        })
      : buildBlankStudentPlanFormState({
          templateType: localTemplateType,
          schoolTitle,
          schoolProfile,
        });
    setFormState(fresh);
    setSavedNotice('បានកំណត់ឡើងវិញតាមប្រភព ១–៣');
  };

  return (
    <div className="space-y-4">
      {/* Compact Controls Toolbar */}
      <div className="flex flex-wrap items-center justify-between gap-3 pb-3 border-b border-slate-200/80">
        <div className="flex flex-wrap items-center gap-3">
          {/* Segmented Template Switcher: Grade 7 vs Grades 8-12 */}
          <div className="inline-flex items-center p-1 bg-slate-100 rounded-xl">
            <button
              type="button"
              onClick={() => handleSwitchTemplate('grade7')}
              className={`px-3 py-1.5 text-xs rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                localTemplateType === 'grade7'
                  ? 'bg-white text-blue-900 shadow-xs font-bold'
                  : 'text-slate-600 hover:text-slate-900 font-medium'
              }`}
            >
              ទម្រង់ថ្នាក់ទី ៧
            </button>
            <button
              type="button"
              onClick={() => handleSwitchTemplate('grade8_12')}
              className={`px-3 py-1.5 text-xs rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                localTemplateType === 'grade8_12'
                  ? 'bg-white text-blue-900 shadow-xs font-bold'
                  : 'text-slate-600 hover:text-slate-900 font-medium'
              }`}
            >
              ទម្រង់ថ្នាក់ទី ៨ ដល់ ១២
            </button>
          </div>

          {plan ? (
            <span className="text-xs text-slate-600 whitespace-nowrap">
              សម្គាល់តាមថ្នាក់៖{' '}
              <strong className="text-slate-900">
                {autoDetectedType === 'grade7' ? 'ថ្នាក់ទី ៧' : 'ថ្នាក់ទី ៨–១២'}
              </strong>
              {plan.studentId4 && (
                <>
                  <span aria-hidden="true"> · </span>
                  <span className="font-mono tabular-nums text-blue-800 font-semibold">
                    អត្តលេខ {plan.studentId4}
                  </span>
                </>
              )}
            </span>
          ) : (
            <span className="text-xs text-slate-500">
              ទម្រង់គំរូទទេ (អាចបំពេញផ្ទាល់ ឬជ្រើសសិស្សពីបញ្ជី)
            </span>
          )}

          {savedNotice && (
            <span className="text-xs text-emerald-700 font-medium whitespace-nowrap">
              {savedNotice}
            </span>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          {typeof studentIndex === 'number' &&
            typeof totalStudents === 'number' &&
            totalStudents > 1 && (
              <div className="inline-flex items-center gap-1 mr-1">
                <button
                  type="button"
                  onClick={onPrevStudent}
                  disabled={studentIndex <= 0}
                  aria-label="សិស្សមុន"
                  className="p-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-lg border border-slate-200 disabled:opacity-40 cursor-pointer"
                >
                  <ChevronLeft className="w-3.5 h-3.5" />
                </button>
                <span className="text-xs font-mono tabular-nums text-slate-600 px-1.5">
                  {studentIndex + 1} / {totalStudents}
                </span>
                <button
                  type="button"
                  onClick={onNextStudent}
                  disabled={studentIndex >= totalStudents - 1}
                  aria-label="សិស្សបន្ទាប់"
                  className="p-1.5 text-slate-600 hover:text-slate-900 hover:bg-slate-100 rounded-lg border border-slate-200 disabled:opacity-40 cursor-pointer"
                >
                  <ChevronRight className="w-3.5 h-3.5" />
                </button>
              </div>
            )}

          <a
            href="/assets/aistudio/appendix_25_32_c6f0c98c.html"
            target="_blank"
            rel="noopener noreferrer"
            className="px-2.5 py-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0"
          >
            <ExternalLink className="w-3.5 h-3.5" />
            <span>ឯកសារគំរូដើម (២៥–៣២)</span>
          </a>

          <button
            type="button"
            onClick={handleResetToSource}
            className="px-2.5 py-1.5 text-xs font-medium text-slate-700 bg-white border border-slate-200 hover:bg-slate-50 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            <span>កំណត់ឡើងវិញ</span>
          </button>

          <button
            type="button"
            onClick={() => exportOfficialStudentPlanExcel([formState])}
            className="px-3 py-1.5 text-xs font-semibold text-emerald-800 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <FileSpreadsheet className="w-3.5 h-3.5" />
            <span>Excel (.xlsx)</span>
          </button>

          <button
            type="button"
            onClick={() => exportOfficialStudentPlanPdf([formState])}
            className="px-3 py-1.5 text-xs font-semibold text-white bg-blue-700 hover:bg-blue-800 rounded-lg inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Printer className="w-3.5 h-3.5" />
            <span>បោះពុម្ព / PDF (A4 ផ្តេក)</span>
          </button>
        </div>
      </div>

      {/* Authentic Official MoEYS Paper Form (Pages 28–29) */}
      <div className="bg-white border border-slate-300 rounded-xl shadow-xs p-5 sm:p-7 space-y-5 text-slate-900">
        {/* Official Kingdom & Appendix Header */}
        <div className="text-center space-y-1">
          <p className="text-sm font-bold tracking-wide text-slate-900">ព្រះរាជាណាចក្រកម្ពុជា</p>
          <p className="text-xs font-semibold text-slate-800">ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
          <div className="w-24 h-px bg-slate-300 mx-auto my-2" />
          <p className="text-xs font-bold text-blue-900">ឧបសម្ព័ន្ធ ១.១</p>
          <h4 className="text-base sm:text-lg font-bold text-slate-950">
            ផែនការសិក្សារបស់សិស្ស
          </h4>
          <div className="flex flex-wrap items-center justify-center gap-2 text-xs font-semibold text-slate-700 pt-0.5">
            <span>{getTemplateTitleKm(localTemplateType)}</span>
            <span aria-hidden="true">·</span>
            <label className="inline-flex items-center gap-1 font-normal text-slate-600">
              <span>ឆ្នាំសិក្សា៖</span>
              <input
                type="text"
                value={formState.academicYear}
                onChange={(e) => handleHeaderFieldChange('academicYear', e.target.value)}
                className="w-24 text-center font-semibold text-slate-900 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none bg-transparent"
              />
            </label>
          </div>
        </div>

        {/* Official Dotted-Underline Student & Family Profile Fields */}
        <div className="space-y-2.5 text-xs pt-2 border-t border-slate-200/80">
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-12 gap-x-4 gap-y-2.5">
            <label className="lg:col-span-4 flex items-baseline gap-1.5">
              <span className="font-semibold text-slate-700 whitespace-nowrap">ឈ្មោះសិស្ស៖</span>
              <input
                type="text"
                value={formState.studentName}
                onChange={(e) => handleHeaderFieldChange('studentName', e.target.value)}
                placeholder="គោត្តនាម-នាម"
                className="flex-1 min-w-0 font-semibold text-slate-950 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
              />
            </label>

            <label className="lg:col-span-2 flex items-baseline gap-1.5">
              <span className="font-semibold text-slate-700 whitespace-nowrap">អត្តលេខ៖</span>
              <input
                type="text"
                value={formState.studentId4}
                onChange={(e) => handleHeaderFieldChange('studentId4', e.target.value)}
                placeholder="៤ខ្ទង់"
                className="flex-1 min-w-0 font-mono tabular-nums font-bold text-blue-900 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
              />
            </label>

            <label className="lg:col-span-2 flex items-baseline gap-1.5">
              <span className="font-semibold text-slate-700 whitespace-nowrap">ភេទ៖</span>
              <input
                type="text"
                value={formState.gender}
                onChange={(e) => handleHeaderFieldChange('gender', e.target.value)}
                placeholder="ប្រុស/ស្រី"
                className="flex-1 min-w-0 text-slate-900 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
              />
            </label>

            <label className="lg:col-span-2 flex items-baseline gap-1.5">
              <span className="font-semibold text-slate-700 whitespace-nowrap">ថ្នាក់ទី៖</span>
              <input
                type="text"
                value={formState.gradeClass}
                onChange={(e) => handleHeaderFieldChange('gradeClass', e.target.value)}
                placeholder={localTemplateType === 'grade7' ? '៧ក' : '៨ក–១២ក'}
                className="flex-1 min-w-0 font-semibold text-slate-900 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
              />
            </label>

            <label className="lg:col-span-2 flex items-baseline gap-1.5">
              <span className="font-semibold text-slate-700 whitespace-nowrap">គ្រួសារ៖</span>
              <input
                type="text"
                value={formState.familyStatus}
                onChange={(e) => handleHeaderFieldChange('familyStatus', e.target.value)}
                placeholder="ស្ថានភាពគ្រួសារ"
                className="flex-1 min-w-0 text-slate-900 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
              />
            </label>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-12 gap-x-4 gap-y-2.5">
            <label className="lg:col-span-4 flex items-baseline gap-1.5">
              <span className="font-semibold text-slate-700 whitespace-nowrap">សាលារៀន៖</span>
              <input
                type="text"
                value={formState.schoolName}
                onChange={(e) => handleHeaderFieldChange('schoolName', e.target.value)}
                className="flex-1 min-w-0 text-slate-900 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
              />
            </label>

            <label className="lg:col-span-2 flex items-baseline gap-1.5">
              <span className="font-semibold text-slate-700 whitespace-nowrap">ខេត្ត/រាជធានី៖</span>
              <input
                type="text"
                value={formState.province}
                onChange={(e) => handleHeaderFieldChange('province', e.target.value)}
                className="flex-1 min-w-0 text-slate-900 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
              />
            </label>

            <label className="lg:col-span-3 flex items-baseline gap-1.5">
              <span className="font-semibold text-slate-700 whitespace-nowrap">ឈ្មោះមាតាបិតា៖</span>
              <input
                type="text"
                value={formState.parentName}
                onChange={(e) => handleHeaderFieldChange('parentName', e.target.value)}
                className="flex-1 min-w-0 text-slate-900 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
              />
            </label>

            <label className="lg:col-span-3 flex items-baseline gap-1.5">
              <span className="font-semibold text-slate-700 whitespace-nowrap">លេខទូរស័ព្ទ៖</span>
              <input
                type="text"
                value={formState.parentPhone}
                onChange={(e) => handleHeaderFieldChange('parentPhone', e.target.value)}
                className="flex-1 min-w-0 font-mono tabular-nums text-slate-900 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
              />
            </label>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-12 gap-x-4 gap-y-2.5">
            <label className="lg:col-span-6 flex items-baseline gap-1.5">
              <span className="font-semibold text-slate-700 whitespace-nowrap">
                ឈ្មោះគ្រូបន្ទុកថ្នាក់៖
              </span>
              <input
                type="text"
                value={formState.homeroomTeacherName}
                onChange={(e) => handleHeaderFieldChange('homeroomTeacherName', e.target.value)}
                className="flex-1 min-w-0 text-slate-900 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
              />
            </label>

            <label className="lg:col-span-6 flex items-baseline gap-1.5">
              <span className="font-semibold text-slate-700 whitespace-nowrap">
                លេខទូរស័ព្ទគ្រូបន្ទុកថ្នាក់៖
              </span>
              <input
                type="text"
                value={formState.homeroomTeacherPhone}
                onChange={(e) => handleHeaderFieldChange('homeroomTeacherPhone', e.target.value)}
                className="flex-1 min-w-0 font-mono tabular-nums text-slate-900 border-b border-dotted border-slate-400 focus:border-blue-700 focus:outline-none pb-0.5 bg-transparent"
              />
            </label>
          </div>
        </div>

        {/* Official MoEYS 100-pt & 50-pt Grading Scale Legend */}
        <div className="px-3.5 py-2.5 rounded-lg bg-slate-50 border border-slate-200/90 text-[11px] text-slate-700 space-y-1 font-medium">
          <p>{OFFICIAL_SCALE_100_TEXT}</p>
          <p>{OFFICIAL_SCALE_50_TEXT}</p>
        </div>

        {/* Official Grade 7 Page 26: Foundational Khmer & Mathematics Diagnostic Tables (ទី៧ – ទី៣) */}
        {localTemplateType === 'grade7' && (
          <div className="space-y-4 pt-1">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h5 className="text-xs font-bold text-blue-950">
                មុខវិជ្ជាគោល ភាសាខ្មែរ និងគណិតវិទ្យា (កម្រិតលទ្ធផលសិក្សានៅដើមឆ្នាំ · ទំព័រ ២៦)
              </h5>
              <span className="text-[11px] text-slate-500">
                កម្រិតថ្នាក់ ទី៧ ដល់ ទី៣ · តាមដាន ៤ ត្រីមាស និងចុងឆ្នាំ
              </span>
            </div>

            {/* Grade 7 Table A: Khmer Foundational Reading & Literacy Competencies */}
            <div className="overflow-x-auto border border-slate-400 rounded-md">
              <table className="w-full border-collapse text-[11px] min-w-[1040px]">
                <thead>
                  <tr className="bg-slate-100 text-slate-900 font-bold">
                    <th
                      rowSpan={3}
                      className="border border-slate-400 px-2 py-1.5 text-center w-16 sticky left-0 z-20 bg-slate-100"
                    >
                      កម្រិតថ្នាក់
                    </th>
                    <th
                      colSpan={6}
                      className="border border-slate-400 px-2 py-1.5 text-center bg-blue-50/70 text-blue-950"
                    >
                      មុខវិជ្ជាភាសាខ្មែរ — កម្រិតលទ្ធផលសិក្សានៅដើមឆ្នាំ
                    </th>
                    <th
                      colSpan={8}
                      className="border border-slate-400 px-2 py-1.5 text-center bg-slate-100"
                    >
                      លទ្ធផលតាមត្រីមាស
                    </th>
                    <th
                      colSpan={2}
                      rowSpan={2}
                      className="border border-slate-400 px-1.5 py-1.5 text-center bg-emerald-50/70 text-emerald-950 leading-tight"
                    >
                      កម្រិតពិន្ទុនៅចុងឆ្នាំ
                    </th>
                  </tr>
                  <tr className="bg-slate-50 text-slate-800 font-semibold">
                    {GRADE_7_KHMER_COMPETENCIES.map((col) => (
                      <th
                        key={col.key}
                        rowSpan={2}
                        className="border border-slate-400 px-1.5 py-1 text-center leading-tight min-w-[74px]"
                      >
                        {col.labelKm}
                      </th>
                    ))}
                    {GRADE_7_QUARTERS.map((q) => (
                      <th
                        key={q.key}
                        colSpan={2}
                        className="border border-slate-400 px-1 py-1 text-center whitespace-nowrap"
                      >
                        {q.labelKm}
                      </th>
                    ))}
                  </tr>
                  <tr className="bg-slate-50/80 text-[10px] text-slate-600 font-medium">
                    {GRADE_7_QUARTERS.map((q) => (
                      <React.Fragment key={q.key}>
                        <th className="border border-slate-400 px-0.5 py-1 text-center w-10 bg-blue-50/30">
                          ផែន
                        </th>
                        <th className="border border-slate-400 px-0.5 py-1 text-center w-10">
                          សម្រេច
                        </th>
                      </React.Fragment>
                    ))}
                    <th className="border border-slate-400 px-0.5 py-1 text-center w-11 bg-emerald-50/40">
                      ផែន
                    </th>
                    <th className="border border-slate-400 px-0.5 py-1 text-center w-11 bg-emerald-50/40">
                      សម្រេច
                    </th>
                  </tr>
                </thead>
                <tbody className="bg-white">
                  {formState.grade7KhmerDiag.map((row) => (
                    <tr key={row.levelKm} className="hover:bg-blue-50/20">
                      <td className="border border-slate-300 px-2 py-1 text-center font-bold text-slate-900 sticky left-0 z-10 bg-white">
                        {row.levelKm}
                      </td>
                      {GRADE_7_KHMER_COMPETENCIES.map((col) => {
                        const val = row[col.key];
                        const grade =
                          col.key === 'baselineScore' ? inferGradeFromCellText(val, 100) : '';
                        return (
                          <td
                            key={col.key}
                            className={`border border-slate-300 p-0 ${
                              col.key === 'baselineScore' ? 'bg-slate-50/50' : ''
                            }`}
                          >
                            <input
                              type="text"
                              value={val}
                              onChange={(e) =>
                                handleKhmerDiagFieldChange(row.levelKm, col.key, e.target.value)
                              }
                              aria-label={`ភាសាខ្មែរ ${row.levelKm} ${col.labelKm}`}
                              className={`w-full px-1 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-blue-50/60 focus:outline-none ${getGradeInputColor(
                                grade
                              )}`}
                            />
                          </td>
                        );
                      })}
                      {GRADE_7_QUARTERS.map((q) => {
                        const cell = row[q.key];
                        return (
                          <React.Fragment key={q.key}>
                            <td className="border border-slate-300 p-0 bg-blue-50/15">
                              <input
                                type="text"
                                value={cell.plan}
                                onChange={(e) =>
                                  handleKhmerDiagPeriodChange(
                                    row.levelKm,
                                    q.key,
                                    'plan',
                                    e.target.value
                                  )
                                }
                                aria-label={`ភាសាខ្មែរ ${row.levelKm} ${q.labelKm} ផែន`}
                                className={`w-full px-0.5 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-blue-50 focus:outline-none ${getGradeInputColor(
                                  inferGradeFromCellText(cell.plan, 100)
                                )}`}
                              />
                            </td>
                            <td className="border border-slate-300 p-0">
                              <input
                                type="text"
                                value={cell.actual}
                                onChange={(e) =>
                                  handleKhmerDiagPeriodChange(
                                    row.levelKm,
                                    q.key,
                                    'actual',
                                    e.target.value
                                  )
                                }
                                aria-label={`ភាសាខ្មែរ ${row.levelKm} ${q.labelKm} សម្រេច`}
                                className={`w-full px-0.5 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-emerald-50/60 focus:outline-none ${getGradeInputColor(
                                  inferGradeFromCellText(cell.actual, 100)
                                )}`}
                              />
                            </td>
                          </React.Fragment>
                        );
                      })}
                      <td className="border border-slate-300 p-0 bg-emerald-50/20">
                        <input
                          type="text"
                          value={row.endYear.plan}
                          onChange={(e) =>
                            handleKhmerDiagPeriodChange(
                              row.levelKm,
                              'endYear',
                              'plan',
                              e.target.value
                            )
                          }
                          aria-label={`ភាសាខ្មែរ ${row.levelKm} ចុងឆ្នាំ ផែន`}
                          className={`w-full px-0.5 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-emerald-50 focus:outline-none ${getGradeInputColor(
                            inferGradeFromCellText(row.endYear.plan, 100)
                          )}`}
                        />
                      </td>
                      <td className="border border-slate-300 p-0 bg-emerald-50/10">
                        <input
                          type="text"
                          value={row.endYear.actual}
                          onChange={(e) =>
                            handleKhmerDiagPeriodChange(
                              row.levelKm,
                              'endYear',
                              'actual',
                              e.target.value
                            )
                          }
                          aria-label={`ភាសាខ្មែរ ${row.levelKm} ចុងឆ្នាំ សម្រេច`}
                          className={`w-full px-0.5 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-emerald-50 focus:outline-none ${getGradeInputColor(
                            inferGradeFromCellText(row.endYear.actual, 100)
                          )}`}
                        />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            {/* Grade 7 Table B: Mathematics Foundational Diagnostic A–F Matrix */}
            <div className="overflow-x-auto border border-slate-400 rounded-md">
              <table className="w-full border-collapse text-[11px] min-w-[1040px]">
                <thead>
                  <tr className="bg-slate-100 text-slate-900 font-bold">
                    <th
                      rowSpan={3}
                      className="border border-slate-400 px-2 py-1.5 text-center w-16 sticky left-0 z-20 bg-slate-100"
                    >
                      កម្រិតថ្នាក់
                    </th>
                    <th
                      colSpan={6}
                      className="border border-slate-400 px-2 py-1.5 text-center bg-blue-50/70 text-blue-950"
                    >
                      មុខវិជ្ជាគណិតវិទ្យា — កម្រិតលទ្ធផលសិក្សានៅដើមឆ្នាំ
                    </th>
                    <th
                      colSpan={8}
                      className="border border-slate-400 px-2 py-1.5 text-center bg-slate-100"
                    >
                      លទ្ធផលតាមត្រីមាស
                    </th>
                    <th
                      colSpan={2}
                      rowSpan={2}
                      className="border border-slate-400 px-1.5 py-1.5 text-center bg-emerald-50/70 text-emerald-950 leading-tight"
                    >
                      កម្រិតពិន្ទុនៅចុងឆ្នាំ
                    </th>
                  </tr>
                  <tr className="bg-slate-50 text-slate-800 font-semibold">
                    {GRADE_7_MATH_GRADE_COLS.map((col) => (
                      <th
                        key={col.key}
                        rowSpan={2}
                        className="border border-slate-400 px-1.5 py-1 text-center font-mono min-w-[46px]"
                      >
                        {col.label}
                      </th>
                    ))}
                    {GRADE_7_QUARTERS.map((q) => (
                      <th
                        key={q.key}
                        colSpan={2}
                        className="border border-slate-400 px-1 py-1 text-center whitespace-nowrap"
                      >
                        {q.labelKm}
                      </th>
                    ))}
                  </tr>
                  <tr className="bg-slate-50/80 text-[10px] text-slate-600 font-medium">
                    {GRADE_7_QUARTERS.map((q) => (
                      <React.Fragment key={q.key}>
                        <th className="border border-slate-400 px-0.5 py-1 text-center w-10 bg-blue-50/30">
                          ផែន
                        </th>
                        <th className="border border-slate-400 px-0.5 py-1 text-center w-10">
                          សម្រេច
                        </th>
                      </React.Fragment>
                    ))}
                    <th className="border border-slate-400 px-0.5 py-1 text-center w-11 bg-emerald-50/40">
                      ផែន
                    </th>
                    <th className="border border-slate-400 px-0.5 py-1 text-center w-11 bg-emerald-50/40">
                      សម្រេច
                    </th>
                  </tr>
                </thead>
                <tbody className="bg-white">
                  {formState.grade7MathDiag.map((row) => (
                    <tr key={row.levelKm} className="hover:bg-blue-50/20">
                      <td className="border border-slate-300 px-2 py-1 text-center font-bold text-slate-900 sticky left-0 z-10 bg-white">
                        {row.levelKm}
                      </td>
                      {GRADE_7_MATH_GRADE_COLS.map((col) => (
                        <td key={col.key} className="border border-slate-300 p-0">
                          <input
                            type="text"
                            value={row[col.key]}
                            onChange={(e) =>
                              handleMathDiagFieldChange(row.levelKm, col.key, e.target.value)
                            }
                            aria-label={`គណិតវិទ្យា ${row.levelKm} និទ្ទេស ${col.label}`}
                            className={`w-full px-1 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-blue-50/60 focus:outline-none ${getGradeInputColor(
                              row[col.key] ? col.label : ''
                            )}`}
                          />
                        </td>
                      ))}
                      {GRADE_7_QUARTERS.map((q) => {
                        const cell = row[q.key];
                        return (
                          <React.Fragment key={q.key}>
                            <td className="border border-slate-300 p-0 bg-blue-50/15">
                              <input
                                type="text"
                                value={cell.plan}
                                onChange={(e) =>
                                  handleMathDiagPeriodChange(
                                    row.levelKm,
                                    q.key,
                                    'plan',
                                    e.target.value
                                  )
                                }
                                aria-label={`គណិតវិទ្យា ${row.levelKm} ${q.labelKm} ផែន`}
                                className={`w-full px-0.5 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-blue-50 focus:outline-none ${getGradeInputColor(
                                  inferGradeFromCellText(cell.plan, 100)
                                )}`}
                              />
                            </td>
                            <td className="border border-slate-300 p-0">
                              <input
                                type="text"
                                value={cell.actual}
                                onChange={(e) =>
                                  handleMathDiagPeriodChange(
                                    row.levelKm,
                                    q.key,
                                    'actual',
                                    e.target.value
                                  )
                                }
                                aria-label={`គណិតវិទ្យា ${row.levelKm} ${q.labelKm} សម្រេច`}
                                className={`w-full px-0.5 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-emerald-50/60 focus:outline-none ${getGradeInputColor(
                                  inferGradeFromCellText(cell.actual, 100)
                                )}`}
                              />
                            </td>
                          </React.Fragment>
                        );
                      })}
                      <td className="border border-slate-300 p-0 bg-emerald-50/20">
                        <input
                          type="text"
                          value={row.endYear.plan}
                          onChange={(e) =>
                            handleMathDiagPeriodChange(
                              row.levelKm,
                              'endYear',
                              'plan',
                              e.target.value
                            )
                          }
                          aria-label={`គណិតវិទ្យា ${row.levelKm} ចុងឆ្នាំ ផែន`}
                          className={`w-full px-0.5 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-emerald-50 focus:outline-none ${getGradeInputColor(
                            inferGradeFromCellText(row.endYear.plan, 100)
                          )}`}
                        />
                      </td>
                      <td className="border border-slate-300 p-0 bg-emerald-50/10">
                        <input
                          type="text"
                          value={row.endYear.actual}
                          onChange={(e) =>
                            handleMathDiagPeriodChange(
                              row.levelKm,
                              'endYear',
                              'actual',
                              e.target.value
                            )
                          }
                          aria-label={`គណិតវិទ្យា ${row.levelKm} ចុងឆ្នាំ សម្រេច`}
                          className={`w-full px-0.5 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-emerald-50 focus:outline-none ${getGradeInputColor(
                            inferGradeFromCellText(row.endYear.actual, 100)
                          )}`}
                        />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* Section Heading for the 10-Subject Monthly Matrix (Page 27 for Grade 7, Page 29 for Grades 8-12) */}
        <div className="space-y-2">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h5 className="text-xs font-bold text-slate-900">
              មុខវិជ្ជាទាំង ១០ ({localTemplateType === 'grade7' ? 'ទំព័រ ២៧' : 'ទំព័រ ២៩'})
            </h5>
            <span className="text-[11px] text-slate-500">
              តាមដានពិន្ទុប្រចាំខែ ខែមករា ដល់ ខែតុលា (ផែន / សម្រេច)
            </span>
          </div>

          {/* Official 24-Column Subject × 10-Month Matrix (Exact Pages 27 & 29 Structure) */}
          <div className="overflow-x-auto border border-slate-400 rounded-md">
            <table className="w-full border-collapse text-[11px] min-w-[1160px]">
              <thead>
                <tr className="bg-slate-100 text-slate-900 font-bold">
                  <th
                    rowSpan={3}
                    className="border border-slate-400 px-2.5 py-2 text-left min-w-[132px] sticky left-0 z-20 bg-slate-100"
                  >
                    មុខវិជ្ជា
                  </th>
                  <th
                    rowSpan={3}
                    className="border border-slate-400 px-1.5 py-2 text-center min-w-[78px] leading-tight"
                  >
                    កម្រិតពិន្ទុ នៅដើមឆ្នាំ
                  </th>
                <th
                  colSpan={months.length * 2}
                  className="border border-slate-400 px-2 py-1.5 text-center bg-blue-50/60 text-blue-950"
                >
                  លទ្ធផលពិន្ទុសម្រេចបានតាមខែ ផ្អែកលើផែនការរៀនសូត្រប្រចាំខែ
                </th>
                <th
                  colSpan={2}
                  rowSpan={2}
                  className="border border-slate-400 px-1.5 py-1.5 text-center bg-emerald-50/70 text-emerald-950 leading-tight"
                >
                  កម្រិតពិន្ទុ នៅចុងឆ្នាំ
                </th>
              </tr>
              <tr className="bg-slate-50 text-slate-800 font-semibold">
                {months.map((m) => (
                  <th
                    key={m.key}
                    colSpan={2}
                    className="border border-slate-400 px-1 py-1 text-center whitespace-nowrap"
                  >
                    {m.shortKm}
                  </th>
                ))}
              </tr>
              <tr className="bg-slate-50/80 text-[10px] text-slate-600 font-medium">
                {months.map((m) => (
                  <React.Fragment key={m.key}>
                    <th className="border border-slate-400 px-0.5 py-1 text-center w-10 bg-blue-50/30">
                      ផែន
                    </th>
                    <th className="border border-slate-400 px-0.5 py-1 text-center w-10">
                      សម្រេច
                    </th>
                  </React.Fragment>
                ))}
                <th className="border border-slate-400 px-0.5 py-1 text-center w-11 bg-emerald-50/40">
                  ផែន
                </th>
                <th className="border border-slate-400 px-0.5 py-1 text-center w-11 bg-emerald-50/40">
                  សម្រេច
                </th>
              </tr>
            </thead>
            <tbody className="bg-white">
              {formState.rows.map((row) => {
                const baseGrade =
                  row.baselineGrade || inferGradeFromCellText(row.baseline, row.maxScore);
                const endPlanGrade = inferGradeFromCellText(row.endPlan, row.maxScore);
                const endActualGrade = inferGradeFromCellText(row.endActual, row.maxScore);
                return (
                  <tr key={row.subjectId} className="hover:bg-blue-50/20">
                    <td className="border border-slate-300 px-2.5 py-1 font-semibold text-slate-900 whitespace-nowrap sticky left-0 z-10 bg-white">
                      <span>{row.labelKm}</span>
                      <span className="ml-1 text-[10px] font-mono font-normal text-slate-400">
                        /{row.maxScore}
                      </span>
                    </td>
                    <td className="border border-slate-300 p-0 bg-slate-50/40">
                      <input
                        type="text"
                        value={row.baseline}
                        onChange={(e) =>
                          handleRowFieldChange(row.subjectId, 'baseline', e.target.value)
                        }
                        aria-label={`${row.labelKm} ពិន្ទុដើមឆ្នាំ`}
                        className={`w-full px-1 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-blue-50/60 focus:outline-none ${getGradeInputColor(
                          baseGrade
                        )}`}
                      />
                    </td>
                    {months.map((m) => {
                      const cell = row.months[m.key] || { plan: '', actual: '' };
                      const planGrade = inferGradeFromCellText(cell.plan, row.maxScore);
                      const actualGrade = inferGradeFromCellText(cell.actual, row.maxScore);
                      return (
                        <React.Fragment key={m.key}>
                          <td className="border border-slate-300 p-0 bg-blue-50/15">
                            <input
                              type="text"
                              value={cell.plan}
                              onChange={(e) =>
                                handleMonthCellChange(
                                  row.subjectId,
                                  m.key,
                                  'plan',
                                  e.target.value
                                )
                              }
                              aria-label={`${row.labelKm} ${m.labelKm} ផែនការ`}
                              className={`w-full min-w-[38px] px-0.5 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-blue-50 focus:outline-none ${getGradeInputColor(
                                planGrade
                              )}`}
                            />
                          </td>
                          <td className="border border-slate-300 p-0">
                            <input
                              type="text"
                              value={cell.actual}
                              onChange={(e) =>
                                handleMonthCellChange(
                                  row.subjectId,
                                  m.key,
                                  'actual',
                                  e.target.value
                                )
                              }
                              aria-label={`${row.labelKm} ${m.labelKm} សម្រេច`}
                              className={`w-full min-w-[38px] px-0.5 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-emerald-50/60 focus:outline-none ${getGradeInputColor(
                                actualGrade
                              )}`}
                            />
                          </td>
                        </React.Fragment>
                      );
                    })}
                    <td className="border border-slate-300 p-0 bg-emerald-50/20">
                      <input
                        type="text"
                        value={row.endPlan}
                        onChange={(e) =>
                          handleRowFieldChange(row.subjectId, 'endPlan', e.target.value)
                        }
                        aria-label={`${row.labelKm} ចុងឆ្នាំ ផែនការ`}
                        className={`w-full min-w-[42px] px-0.5 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-emerald-50 focus:outline-none ${getGradeInputColor(
                          endPlanGrade
                        )}`}
                      />
                    </td>
                    <td className="border border-slate-300 p-0 bg-emerald-50/10">
                      <input
                        type="text"
                        value={row.endActual}
                        onChange={(e) =>
                          handleRowFieldChange(row.subjectId, 'endActual', e.target.value)
                        }
                        aria-label={`${row.labelKm} ចុងឆ្នាំ សម្រេច`}
                        className={`w-full min-w-[42px] px-0.5 py-1.5 text-center font-mono tabular-nums text-[11px] bg-transparent focus:bg-emerald-50 focus:outline-none ${getGradeInputColor(
                          endActualGrade
                        )}`}
                      />
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
          </div>
        </div>

        {/* Official Page 27 & 29 Signature Footer (4 Roles + Class Management Committee Chair) */}
        <div className="pt-4 space-y-5 text-xs">
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-4 text-center">
            <div className="space-y-8">
              <div>
                <p className="font-semibold text-slate-800">បានឃើញ និងឯកភាព</p>
                <p className="text-slate-600">គ្រូទទួលបន្ទុកថ្នាក់</p>
              </div>
              <p className="text-slate-400 border-t border-dotted border-slate-300 pt-1 mx-4">
                {formState.homeroomTeacherName || 'ហត្ថលេខា និងឈ្មោះ'}
              </p>
            </div>

            <div className="space-y-8">
              <div>
                <p className="font-semibold text-slate-800">ហត្ថលេខាមាតាបិតា</p>
                <p className="text-slate-600">(នៅដើមឆ្នាំសិក្សា)</p>
              </div>
              <p className="text-slate-400 border-t border-dotted border-slate-300 pt-1 mx-4">
                {formState.parentName || 'ហត្ថលេខា / ស្នាមមេដៃ'}
              </p>
            </div>

            <div className="space-y-8">
              <div>
                <p className="font-semibold text-slate-800">ហត្ថលេខាមាតាបិតា</p>
                <p className="text-slate-600">(នៅចុងឆ្នាំសិក្សា)</p>
              </div>
              <p className="text-slate-400 border-t border-dotted border-slate-300 pt-1 mx-4">
                {formState.parentName || 'ហត្ថលេខា / ស្នាមមេដៃ'}
              </p>
            </div>

            <div className="space-y-8">
              <div>
                <p className="font-semibold text-slate-800">ហត្ថលេខា និងឈ្មោះសិស្ស</p>
                <p className="text-slate-600">(សិស្សសាមីខ្លួន)</p>
              </div>
              <p className="text-slate-400 border-t border-dotted border-slate-300 pt-1 mx-4">
                {formState.studentName || 'ហត្ថលេខា និងឈ្មោះ'}
              </p>
            </div>
          </div>

          <div className="text-center max-w-xs mx-auto pt-2 space-y-8">
            <div>
              <p className="font-semibold text-slate-800">បានឃើញ និងឯកភាព</p>
              <p className="text-slate-600">ប្រធាន គ.គ.ថ. (គណៈកម្មការគ្រប់គ្រងថ្នាក់រៀន)</p>
            </div>
            <p className="text-slate-400 border-t border-dotted border-slate-300 pt-1">
              ហត្ថលេខា និងឈ្មោះ
            </p>
          </div>
        </div>
      </div>
    </div>
  );
};
