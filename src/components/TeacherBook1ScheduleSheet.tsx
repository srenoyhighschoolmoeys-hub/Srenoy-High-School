import React, { useMemo, useState } from 'react';
import {
  FileDown,
  Printer,
  RotateCcw,
  Save,
  Users,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import {
  GovernanceBookConfig,
  SchoolProfile,
  StudentRecord,
} from '../types/governance';
import {
  extractFullNameFromCells,
  extractGradeClassFromCells,
  extractParentsWithOccupationFromCells,
  formatGradeRoomClass,
} from '../services/source1MasterStudents';

export interface ScheduleDayRow {
  dayKm: string;
  m1: string; // ព្រឹក ០៥-០៧
  m2: string; // ព្រឹក ០៧-១១
  a1: string; // រសៀល ១១-០១
  a2: string; // រសៀល ០១-០៥
  e1: string; // យប់ ០៥-០៧
  e2: string; // យប់ ០៧-០៩
  other: string; // ផ្សេងៗ
}

export interface ScheduleSigBlock {
  day: string;
  month: string;
  yearDigit: string;
  name: string;
}

export interface Teacher1ScheduleFormState {
  month: string;
  year: string;
  schoolName: string;
  gradeClass: string;
  studentName: string;
  studentGender: string;
  studentPhone: string;
  teacherName: string;
  teacherGender: string;
  teacherPhone: string;
  parentName: string;
  parentGender: string;
  parentPhone: string;
  rows: ScheduleDayRow[];
  sigStudent: ScheduleSigBlock;
  sigTeacher: ScheduleSigBlock;
  sigParent: ScheduleSigBlock;
  sigCct: ScheduleSigBlock;
}

const WEEK_DAYS_KM = ['ចន្ទ', 'អង្គារ', 'ពុធ', 'ព្រហស្បតិ៍', 'សុក្រ', 'សៅរ៍', 'អាទិត្យ'] as const;

const SLOT_KEYS: Array<keyof Omit<ScheduleDayRow, 'dayKm'>> = [
  'm1',
  'm2',
  'a1',
  'a2',
  'e1',
  'e2',
  'other',
];

const ACTIVITY_LEGEND_GROUPS = [
  {
    heading: 'សកម្មភាពសិស្សរៀនមេរៀនមុខវិជ្ជា៖',
    items: [
      '១. រៀនស្វ័យសិក្សាសន្លឹកកិច្ចការ App សន្លឹកកិច្ចការ (ស្វ័យសិក្សា)',
      '២. រៀនជាមួយគ្រូនៅសាលារៀនតាមម៉ោងសិក្សារបស់សាលា (រៀនជាមួយគ្រូនៅសាលារៀន)',
      '៣. រៀនជាមួយសិស្សនៅតាមក្លឹបនៅសាលារៀន (ហ្វឹកហាត់ឆ្លើយ និងបង្កើត ធ្វើលំហាត់ និងបង្កើត ដោះស្រាយចំណោទ និងបង្កើតចំណោទ)',
      '៤. រៀនជាមួយសិស្សតាមក្លឹបនៅតាមផ្ទះ (ហ្វឹកហាត់ឆ្លើយ និងបង្កើត ធ្វើលំហាត់ និងបង្កើតលំហាត់ និងដោះស្រាយចំណោទ និងបង្កើតចំណោទ)',
    ],
  },
  {
    heading: 'សកម្មភាពសិស្សរៀនអនុវត្តគម្រោងស្រាវជ្រាវ៖',
    items: [
      '៥. កំណត់ប្រធានបទគម្រោងស្រាវជ្រាវ បង្កើតក្រុមគម្រោងស្រាវជ្រាវ សរសេរសំណើគម្រោងស្រាវជ្រាវ ឆ្លងសំណើគម្រោងស្រាវជ្រាវជាមួយគ្រូដឹកនាំ សរសេររបាយការណ៍គម្រោងស្រាវជ្រាវ ធ្វើបទបង្ហាញរបាយការណ៍ស្រាវជ្រាវ',
      '៦. ប្រមូលទិន្នន័យព័ត៌មានពីកុំព្យូទ័រ និងទូរស័ព្ទនៅបន្ទប់កុំព្យូទ័រសាលា',
      '៧. ប្រមូលទិន្នន័យព័ត៌មានពីឯកសារនៅបណ្ណាល័យសាលា និងសម្ភាសន៍អ្នកពាក់ព័ន្ធនៅក្នុងថ្នាក់ ក្នុងសាលា ក្នុងភូមិ ក្រៅភូមិ',
      '៨. ប្រមូលទិន្នន័យព័ត៌មានពីលទ្ធផលនៃការដាំ និងចិញ្ចឹម ការផលិត ការផ្តល់សេវា ការលក់ដូរនៅតាមផ្ទះ នៅតាមចម្ការ នៅតាមកសិដ្ឋាន នៅតាមរោងជាង នៅតាមហាង',
    ],
  },
  {
    heading: 'សកម្មភាពសិស្សជួយកិច្ចការនៅក្នុងគ្រួសារ៖',
    items: [
      '៩. ជួយសម្អាតសម្ភារៈក្នុងផ្ទះ បោស ជូតផ្ទះ សម្អាតទីធ្លា.....',
      '១០. ជួយដាំបាយ ធ្វើម្ហូប លាងចានឆ្នាំង មើលប្អូន ចាំផ្ទះ........',
      '១១. ជួយដងទឹក បោកសម្លៀកបំពាក់ មុងភួយ......',
      '១២. ជួយលក់ដូរ ដាំដុះ ចិញ្ចឹម ផលិត ផ្តល់សេវាដើម្បីបានចំណូលជួយគ្រួសារ....',
    ],
  },
];

function createBlankRows(): ScheduleDayRow[] {
  return WEEK_DAYS_KM.map((dayKm) => ({
    dayKm,
    m1: '',
    m2: '',
    a1: '',
    a2: '',
    e1: '',
    e2: '',
    other: '',
  }));
}

function createBlankSig(name = ''): ScheduleSigBlock {
  return { day: '', month: '', yearDigit: '', name };
}

function pickCellFromRecord(cells: Record<string, string> | undefined, hints: string[]): string {
  if (!cells) return '';
  for (const hint of hints) {
    const lower = hint.toLowerCase();
    for (const [k, v] of Object.entries(cells)) {
      if (v && k.toLowerCase().includes(lower)) return v.trim();
    }
  }
  return '';
}

function buildFormFromStudent(
  student: StudentRecord | null,
  schoolName: string,
  teacherOverride?: { name: string; gender: string; phone: string }
): Teacher1ScheduleFormState {
  if (!student) {
    return {
      month: '',
      year: '',
      schoolName,
      gradeClass: '',
      studentName: '',
      studentGender: '',
      studentPhone: '',
      teacherName: teacherOverride?.name || '',
      teacherGender: teacherOverride?.gender || '',
      teacherPhone: teacherOverride?.phone || '',
      parentName: '',
      parentGender: '',
      parentPhone: '',
      rows: createBlankRows(),
      sigStudent: createBlankSig(),
      sigTeacher: createBlankSig(teacherOverride?.name || ''),
      sigParent: createBlankSig(),
      sigCct: createBlankSig(),
    };
  }

  const cells = student.extraFields;
  const fullName = extractFullNameFromCells(cells) || student.fullName;
  const gradeClass =
    extractGradeClassFromCells(cells) || formatGradeRoomClass(student.gradeClass) || student.gradeClass;
  const studentPhone = pickCellFromRecord(cells, ['លេខទូរស័ព្ទសិស្ស', 'ទូរស័ព្ទសិស្ស']);
  const parentName =
    extractParentsWithOccupationFromCells(cells) ||
    student.guardianName ||
    pickCellFromRecord(cells, ['ឈ្មោះឪពុក', 'ឈ្មោះម្តាយ', 'អាណាព្យាបាល']);
  const parentPhone =
    student.guardianPhone ||
    pickCellFromRecord(cells, ['លេខទូរស័ព្ទ (AR)', 'លេខទូរស័ព្ទ (AO)', 'ទូរស័ព្ទអាណាព្យាបាល', 'លេខទូរស័ព្ទ']);

  return {
    month: '',
    year: '',
    schoolName,
    gradeClass,
    studentName: fullName,
    studentGender: student.gender || '',
    studentPhone,
    teacherName: teacherOverride?.name || '',
    teacherGender: teacherOverride?.gender || '',
    teacherPhone: teacherOverride?.phone || '',
    parentName,
    parentGender: '',
    parentPhone,
    rows: createBlankRows(),
    sigStudent: createBlankSig(fullName),
    sigTeacher: createBlankSig(teacherOverride?.name || ''),
    sigParent: createBlankSig(),
    sigCct: createBlankSig(),
  };
}

function escapeHtml(val: string | undefined | null): string {
  return String(val ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function buildSchedulePdfPageHtml(form: Teacher1ScheduleFormState): string {
  const tableRowsHtml = form.rows
    .map(
      (r) => `<tr>
        <th>${escapeHtml(r.dayKm)}</th>
        <td>${escapeHtml(r.m1)}</td>
        <td>${escapeHtml(r.m2)}</td>
        <td>${escapeHtml(r.a1)}</td>
        <td>${escapeHtml(r.a2)}</td>
        <td>${escapeHtml(r.e1)}</td>
        <td>${escapeHtml(r.e2)}</td>
        <td class="other-cell">${escapeHtml(r.other)}</td>
      </tr>`
    )
    .join('');

  const legendHtml = ACTIVITY_LEGEND_GROUPS.map(
    (grp) => `<p class="legend-heading"><b>${escapeHtml(grp.heading)}</b></p>
      ${grp.items.map((item) => `<p class="legend-item">${escapeHtml(item)}</p>`).join('')}`
  ).join('');

  const renderSig = (label: string, sig: ScheduleSigBlock) => `
    <div class="sig-card">
      <div>ថ្ងៃទី <span class="blank short">${escapeHtml(sig.day)}</span> ខែ <span class="blank short">${escapeHtml(sig.month)}</span> ឆ្នាំ២០២<span class="blank tiny">${escapeHtml(sig.yearDigit)}</span></div>
      <div class="sig-role">${escapeHtml(label)}</div>
      <div class="sig-space"></div>
      <div class="sig-name"><span class="blank med">${escapeHtml(sig.name)}</span></div>
    </div>`;

  return `<section class="doc-sheet">
    <div class="doc-top-label">ឧបសម្ព័ន្ធ</div>
    <div class="doc-code-right">ឧបសម្ព័ន្ធ ១.១</div>
    <div class="kingdom">ព្រះរាជាណាចក្រកម្ពុជា<br>ជាតិ សាសនា ព្រះមហាក្សត្រ</div>
    <h1>កាលវិភាគរៀនពេញមួយថ្ងៃ</h1>

    <div class="meta-lines">
      <p>ខែ៖ <span class="blank med">${escapeHtml(form.month)}</span> ឆ្នាំ៖ <span class="blank short">${escapeHtml(form.year)}</span></p>
      <p>សាលារៀន៖ <span class="blank long">${escapeHtml(form.schoolName)}</span> ថ្នាក់ទី៖ <span class="blank short">${escapeHtml(form.gradeClass)}</span></p>
      <p>ឈ្មោះសិស្ស៖ <span class="blank med">${escapeHtml(form.studentName)}</span> ភេទ៖ <span class="blank tiny">${escapeHtml(form.studentGender)}</span> លេខទូរស័ព្ទ៖ <span class="blank med">${escapeHtml(form.studentPhone)}</span></p>
      <p>ឈ្មោះគ្រូទទួលបន្ទុកថ្នាក់៖ <span class="blank med">${escapeHtml(form.teacherName)}</span> ភេទ៖ <span class="blank tiny">${escapeHtml(form.teacherGender)}</span> លេខទូរស័ព្ទ៖ <span class="blank med">${escapeHtml(form.teacherPhone)}</span></p>
      <p>ឈ្មោះមាតាបិតាឬអ្នកអាណាព្យាបាល៖ <span class="blank long">${escapeHtml(form.parentName)}</span> ភេទ៖ <span class="blank tiny">${escapeHtml(form.parentGender)}</span> លេខទូរស័ព្ទ៖ <span class="blank med">${escapeHtml(form.parentPhone)}</span></p>
    </div>

    <table>
      <colgroup>
        <col style="width:11%">
        <col span="6" style="width:10.5%">
        <col style="width:26%">
      </colgroup>
      <thead>
        <tr>
          <th rowspan="3">ថ្ងៃ</th>
          <th colspan="6">សិស្សអាចបំពេញលេខបង្ហាញសកម្មភាពគោលមាននៅខាងក្រោមតារាង<br>(ក្នុងកូឡោនតាមថ្ងៃនិងពេលវេលា)</th>
          <th>ក្នុងករណីចាំបាច់សិស្សអាចសរសេរពន្យល់ឬបញ្ជាក់បន្ថែមនៅក្នុងកូឡោនផ្សេងៗខាងក្រោម</th>
        </tr>
        <tr>
          <th colspan="2">ព្រឹក</th>
          <th colspan="2">រសៀល</th>
          <th colspan="2">យប់</th>
          <th rowspan="2">ផ្សេងៗ</th>
        </tr>
        <tr>
          <th>ម៉ោង<br>០៥-០៧</th>
          <th>ម៉ោង<br>០៧-១១</th>
          <th>ម៉ោង<br>១១-០១</th>
          <th>ម៉ោង<br>០១-០៥</th>
          <th>ម៉ោង<br>០៥-០៧</th>
          <th>ម៉ោង<br>០៧-០៩</th>
        </tr>
      </thead>
      <tbody>
        ${tableRowsHtml}
      </tbody>
    </table>

    <div class="legend-box">
      <p class="legend-title"><b>សម្គាល់៖</b></p>
      ${legendHtml}
    </div>

    <div class="sig-grid">
      ${renderSig('ហត្ថលេខា និងឈ្មោះសិស្សរៀបចំ', form.sigStudent)}
      ${renderSig('ហត្ថលេខា និងឈ្មោះគ្រូទទួលបន្ទុកថ្នាក់', form.sigTeacher)}
      ${renderSig('ហត្ថលេខា និងឈ្មោះអ្នកអាណាព្យាបាល', form.sigParent)}
      ${renderSig('ប្រធាន គគថ', form.sigCct)}
    </div>
  </section>`;
}

export function exportTeacher1SchedulePdf(forms: Teacher1ScheduleFormState[]): void {
  if (forms.length === 0) return;
  const pagesHtml = forms.map(buildSchedulePdfPageHtml).join('\n');
  const title =
    forms.length === 1
      ? `ឧបសម្ព័ន្ធ_១.១_កាលវិភាគរៀនពេញមួយថ្ងៃ_${forms[0].studentName || 'ទម្រង់ទទេ'}`
      : `ឧបសម្ព័ន្ធ_១.១_កាលវិភាគរៀនពេញមួយថ្ងៃ_${forms.length}_នាក់`;

  const html = `<!doctype html>
<html lang="km">
<head>
  <meta charset="utf-8" />
  <title>${escapeHtml(title)}</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Battambang:wght@400;700&family=Noto+Sans+Khmer:wght@400;600;700&display=swap" rel="stylesheet">
  <style>
    @page { size: A4 portrait; margin: 9mm 10mm; }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      padding: 0;
      background: #ffffff;
      color: #0f172a;
      font-family: "Khmer OS Siemreap", "Noto Sans Khmer", "Battambang", sans-serif;
      font-size: 10.5px;
      line-height: 1.48;
    }
    .doc-sheet {
      page-break-after: always;
      break-after: page;
    }
    .doc-sheet:last-child {
      page-break-after: auto;
      break-after: auto;
    }
    .doc-top-label { text-align: center; font-size: 13px; font-weight: 700; }
    .doc-code-right { text-align: right; font-size: 11px; font-weight: 600; margin-top: -2px; }
    .kingdom { text-align: center; font-size: 12px; font-weight: 700; margin: 2px 0; }
    h1 { text-align: center; font-size: 15px; font-weight: 700; margin: 4px 0 6px; }
    .meta-lines p { margin: 2px 0; }
    .blank {
      display: inline-block;
      border-bottom: 1px dotted #475569;
      padding: 0 4px;
      min-height: 14px;
      vertical-align: baseline;
    }
    .blank.tiny { min-width: 34px; text-align: center; }
    .blank.short { min-width: 52px; text-align: center; }
    .blank.med { min-width: 110px; }
    .blank.long { min-width: 175px; }
    table {
      border-collapse: collapse;
      width: 100%;
      table-layout: fixed;
      margin: 6px 0 6px;
    }
    th, td {
      border: 1px solid #334155;
      padding: 3px 4px;
      text-align: center;
      vertical-align: middle;
      font-size: 9.8px;
    }
    thead th {
      background: #f1f5f9;
      font-weight: 700;
    }
    tbody th {
      background: #f8fafc;
      font-weight: 700;
    }
    tbody td {
      height: 22px;
    }
    tbody td.other-cell {
      text-align: left;
    }
    .legend-box {
      margin-top: 4px;
      font-size: 9.5px;
      line-height: 1.42;
    }
    .legend-box p { margin: 1.5px 0; }
    .legend-heading { margin-top: 3px !important; }
    .legend-item { padding-left: 4px; }
    .sig-grid {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 10px 18px;
      text-align: center;
      margin-top: 10px;
      page-break-inside: avoid;
      break-inside: avoid;
    }
    .sig-card {
      font-size: 10px;
    }
    .sig-role {
      font-weight: 600;
      margin-top: 2px;
    }
    .sig-space {
      height: 28px;
    }
  </style>
</head>
<body>
  ${pagesHtml}
</body>
</html>`;

  const iframe = document.createElement('iframe');
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  document.body.appendChild(iframe);

  const doc = iframe.contentWindow?.document;
  if (!doc) {
    document.body.removeChild(iframe);
    return;
  }
  doc.open();
  doc.write(html);
  doc.close();

  const triggerPrint = () => {
    try {
      iframe.contentWindow?.focus();
      iframe.contentWindow?.print();
    } finally {
      setTimeout(() => {
        if (iframe.parentNode) iframe.parentNode.removeChild(iframe);
      }, 2000);
    }
  };

  if (doc.fonts && doc.fonts.ready) {
    doc.fonts.ready.then(() => setTimeout(triggerPrint, 250)).catch(() => setTimeout(triggerPrint, 500));
  } else {
    setTimeout(triggerPrint, 600);
  }
}

function exportTeacher1ScheduleExcel(form: Teacher1ScheduleFormState): void {
  const wb = XLSX.utils.book_new();
  const aoa: Array<Array<string>> = [
    ['ព្រះរាជាណាចក្រកម្ពុជា — ជាតិ សាសនា ព្រះមហាក្សត្រ'],
    ['ឧបសម្ព័ន្ធ ១.១ · កាលវិភាគរៀនពេញមួយថ្ងៃ'],
    [`ខែ៖ ${form.month || '......'}   ឆ្នាំ៖ ${form.year || '......'}   សាលារៀន៖ ${form.schoolName || '......'}   ថ្នាក់ទី៖ ${form.gradeClass || '......'}`],
    [`ឈ្មោះសិស្ស៖ ${form.studentName || '......'}   ភេទ៖ ${form.studentGender || '......'}   លេខទូរស័ព្ទ៖ ${form.studentPhone || '......'}`],
    [`ឈ្មោះគ្រូទទួលបន្ទុកថ្នាក់៖ ${form.teacherName || '......'}   ភេទ៖ ${form.teacherGender || '......'}   លេខទូរស័ព្ទ៖ ${form.teacherPhone || '......'}`],
    [`ឈ្មោះមាតាបិតាឬអ្នកអាណាព្យាបាល៖ ${form.parentName || '......'}   ភេទ៖ ${form.parentGender || '......'}   លេខទូរស័ព្ទ៖ ${form.parentPhone || '......'}`],
    [],
    ['ថ្ងៃ', 'សិស្សអាចបំពេញលេខបង្ហាញសកម្មភាពគោល (១–១២)', '', '', '', '', '', 'ផ្សេងៗ (ពន្យល់បន្ថែម)'],
    ['', 'ព្រឹក', '', 'រសៀល', '', 'យប់', '', 'ផ្សេងៗ'],
    ['', 'ម៉ោង ០៥-០៧', 'ម៉ោង ០៧-១១', 'ម៉ោង ១១-០១', 'ម៉ោង ០១-០៥', 'ម៉ោង ០៥-០៧', 'ម៉ោង ០៧-០៩', ''],
    ...form.rows.map((r) => [r.dayKm, r.m1, r.m2, r.a1, r.a2, r.e1, r.e2, r.other]),
    [],
    ['សម្គាល់៖'],
  ];

  ACTIVITY_LEGEND_GROUPS.forEach((grp) => {
    aoa.push([grp.heading]);
    grp.items.forEach((item) => aoa.push([item]));
  });

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!merges'] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 7 } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: 7 } },
    { s: { r: 2, c: 0 }, e: { r: 2, c: 7 } },
    { s: { r: 3, c: 0 }, e: { r: 3, c: 7 } },
    { s: { r: 4, c: 0 }, e: { r: 4, c: 7 } },
    { s: { r: 5, c: 0 }, e: { r: 5, c: 7 } },
    { s: { r: 7, c: 0 }, e: { r: 9, c: 0 } },
    { s: { r: 7, c: 1 }, e: { r: 7, c: 6 } },
    { s: { r: 8, c: 1 }, e: { r: 8, c: 2 } },
    { s: { r: 8, c: 3 }, e: { r: 8, c: 4 } },
    { s: { r: 8, c: 5 }, e: { r: 8, c: 6 } },
    { s: { r: 8, c: 7 }, e: { r: 9, c: 7 } },
  ];
  ws['!cols'] = [
    { wch: 13 },
    { wch: 13 },
    { wch: 13 },
    { wch: 13 },
    { wch: 13 },
    { wch: 13 },
    { wch: 13 },
    { wch: 28 },
  ];

  XLSX.utils.book_append_sheet(wb, ws, 'ឧបសម្ព័ន្ធ ១.១');
  const stamp = new Date().toISOString().slice(0, 10);
  const safeName = (form.studentName || 'ទម្រង់ទទេ').replace(/[\\/:*?"<>|]/g, '_');
  XLSX.writeFile(wb, `គ-០១_ឧបសម្ព័ន្ធ_១.១_${safeName}_${stamp}.xlsx`);
}

interface TeacherBook1ScheduleSheetProps {
  book: GovernanceBookConfig;
  students: StudentRecord[];
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  tabExists: boolean;
  onSaveToSheet: (book: GovernanceBookConfig, values: Record<string, string>) => void;
}

export const TeacherBook1ScheduleSheet: React.FC<TeacherBook1ScheduleSheetProps> = ({
  book,
  students,
  schoolTitle,
  schoolProfile,
  tabExists,
  onSaveToSheet,
}) => {
  const defaultSchoolName = schoolProfile?.schoolName || schoolTitle || '';
  const activeStudents = useMemo(
    () => students.filter((s) => s.status !== 'ផ្អាកការសិក្សា' && s.status !== 'ផ្លាស់ចេញ'),
    [students]
  );

  const classOptions = useMemo(() => {
    const set = new Set<string>();
    activeStudents.forEach((s) => {
      const cls =
        extractGradeClassFromCells(s.extraFields) ||
        formatGradeRoomClass(s.gradeClass) ||
        s.gradeClass;
      if (cls) set.add(cls);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
  }, [activeStudents]);

  const [selectedClass, setSelectedClass] = useState<string>('ALL');
  const [selectedStudentId, setSelectedStudentId] = useState<string>('');
  const [form, setForm] = useState<Teacher1ScheduleFormState>(() =>
    buildFormFromStudent(null, defaultSchoolName)
  );
  const [sheetPathway, setSheetPathway] = useState('គន្លងវិទ្យាសាស្ត្រ');
  const [sheetParentSigned, setSheetParentSigned] = useState('មាន (✓)');
  const [sheetCctSigned, setSheetCctSigned] = useState('មាន (✓)');

  const filteredStudents = useMemo(() => {
    if (selectedClass === 'ALL') return activeStudents;
    return activeStudents.filter((s) => {
      const cls =
        extractGradeClassFromCells(s.extraFields) ||
        formatGradeRoomClass(s.gradeClass) ||
        s.gradeClass;
      return cls === selectedClass;
    });
  }, [activeStudents, selectedClass]);

  const handleSelectStudent = (studentId: string) => {
    setSelectedStudentId(studentId);
    const match = activeStudents.find((s) => s.studentId === studentId) || null;
    setForm((prev) =>
      buildFormFromStudent(match, prev.schoolName || defaultSchoolName, {
        name: prev.teacherName,
        gender: prev.teacherGender,
        phone: prev.teacherPhone,
      })
    );
  };

  const updateField = <K extends keyof Teacher1ScheduleFormState>(
    key: K,
    value: Teacher1ScheduleFormState[K]
  ) => {
    setForm((prev) => ({ ...prev, [key]: value }));
  };

  const updateCell = (
    dayIdx: number,
    slotKey: keyof Omit<ScheduleDayRow, 'dayKm'>,
    value: string
  ) => {
    setForm((prev) => ({
      ...prev,
      rows: prev.rows.map((r, idx) => (idx === dayIdx ? { ...r, [slotKey]: value } : r)),
    }));
  };

  const updateSig = (
    sigKey: 'sigStudent' | 'sigTeacher' | 'sigParent' | 'sigCct',
    field: keyof ScheduleSigBlock,
    value: string
  ) => {
    setForm((prev) => ({
      ...prev,
      [sigKey]: { ...prev[sigKey], [field]: value },
    }));
  };

  const handleReset = () => {
    setSelectedStudentId('');
    setForm(buildFormFromStudent(null, defaultSchoolName));
  };

  const handleBatchPrintClass = () => {
    if (filteredStudents.length === 0) return;
    const batchForms = filteredStudents.map((stu) => ({
      ...buildFormFromStudent(stu, form.schoolName || defaultSchoolName, {
        name: form.teacherName,
        gender: form.teacherGender,
        phone: form.teacherPhone,
      }),
      month: form.month,
      year: form.year,
    }));
    exportTeacher1SchedulePdf(batchForms);
  };

  const handleSave = () => {
    if (!tabExists || !form.studentName.trim() || !form.gradeClass.trim()) return;
    const filledSlots = form.rows.reduce(
      (sum, r) =>
        sum + SLOT_KEYS.filter((k) => k !== 'other' && Boolean(r[k].trim())).length,
      0
    );
    onSaveToSheet(book, {
      date: new Date().toISOString().slice(0, 10),
      monthPeriod: form.month ? `ខែ${form.month}` : 'ខែទី១',
      studentName: form.studentName.trim(),
      gender: form.studentGender.includes('ស្រី') ? 'ស្រី' : 'ប្រុស',
      gradeClass: form.gradeClass.trim(),
      hasSchedule: 'មាន (✓)',
      parentSigned: sheetParentSigned,
      cctSigned: sheetCctSigned,
      educationPathway: sheetPathway,
      monthlyStatus: 'អនុវត្តបានល្អ',
      homeroomTeacher: form.teacherName.trim(),
      note:
        filledSlots > 0
          ? `[ឧបសម្ព័ន្ធ ១.១] កាលវិភាគរៀនពេញមួយថ្ងៃ (${filledSlots} វេន)`
          : '[ឧបសម្ព័ន្ធ ១.១] កាលវិភាគរៀនពេញមួយថ្ងៃ',
    });
  };

  const canSave = Boolean(tabExists && form.studentName.trim() && form.gradeClass.trim());

  return (
    <div className="space-y-5">
      {/* Compact Controls Toolbar (No-Print) */}
      <div className="no-print bg-slate-50 border border-slate-200 rounded-xl p-4 space-y-3">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <p className="text-xs font-mono font-semibold text-blue-900">
              {book.code} · ឧបសម្ព័ន្ធ ១.១ (ទំព័រ ១៣–១៤)
            </p>
            <h4 className="text-base font-bold text-slate-900 mt-0.5">
              កាលវិភាគរៀនពេញមួយថ្ងៃរបស់សិស្ស
            </h4>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => exportTeacher1SchedulePdf([form])}
              className="px-3.5 py-2 text-xs font-semibold text-white bg-blue-900 hover:bg-blue-800 rounded-lg inline-flex items-center gap-1.5 cursor-pointer"
            >
              <Printer className="w-3.5 h-3.5" />
              <span>បោះពុម្ព / PDF</span>
            </button>

            {selectedClass !== 'ALL' && filteredStudents.length > 0 && (
              <button
                type="button"
                onClick={handleBatchPrintClass}
                className="px-3.5 py-2 text-xs font-semibold text-blue-900 bg-blue-50 hover:bg-blue-100 border border-blue-200 rounded-lg inline-flex items-center gap-1.5 cursor-pointer"
              >
                <Users className="w-3.5 h-3.5" />
                <span>បោះពុម្ព PDF ទាំងថ្នាក់ {selectedClass} ({filteredStudents.length})</span>
              </button>
            )}

            <button
              type="button"
              onClick={() => exportTeacher1ScheduleExcel(form)}
              className="px-3 py-2 text-xs font-medium text-emerald-800 bg-emerald-50 hover:bg-emerald-100 border border-emerald-200 rounded-lg inline-flex items-center gap-1.5 cursor-pointer"
            >
              <FileDown className="w-3.5 h-3.5" />
              <span>Excel</span>
            </button>

            <button
              type="button"
              onClick={handleReset}
              className="px-3 py-2 text-xs font-medium text-slate-600 bg-white hover:bg-slate-100 border border-slate-300 rounded-lg inline-flex items-center gap-1.5 cursor-pointer"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              <span>ទម្រង់ទទេ</span>
            </button>

            <button
              type="button"
              disabled={!canSave}
              onClick={handleSave}
              className="px-3.5 py-2 text-xs font-semibold text-white bg-emerald-700 hover:bg-emerald-800 rounded-lg inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50"
            >
              <Save className="w-3.5 h-3.5" />
              <span>រក្សាទុកចូល Sheet</span>
            </button>
          </div>
        </div>

        {/* Class & Student Picker + Sheet Logging Options */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-2.5 pt-2 border-t border-slate-200">
          <div>
            <label className="block text-[11px] font-medium text-slate-600 mb-1">
              ច្រោះតាមថ្នាក់
            </label>
            <select
              value={selectedClass}
              onChange={(e) => {
                setSelectedClass(e.target.value);
                setSelectedStudentId('');
              }}
              className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg bg-white"
            >
              <option value="ALL">ថ្នាក់ទាំងអស់ ({activeStudents.length})</option>
              {classOptions.map((cls) => (
                <option key={cls} value={cls}>
                  ថ្នាក់ {cls}
                </option>
              ))}
            </select>
          </div>

          <div className="lg:col-span-2">
            <label className="block text-[11px] font-medium text-slate-600 mb-1">
              ទាញព័ត៌មានសិស្សស្វ័យប្រវត្តិ (ប្រភពទី ១)
            </label>
            <select
              value={selectedStudentId}
              onChange={(e) => handleSelectStudent(e.target.value)}
              className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg bg-white"
            >
              <option value="">-- ទម្រង់ទទេ (ឬជ្រើសរើសសិស្សដើម្បីបំពេញឈ្មោះ) --</option>
              {filteredStudents.map((s) => {
                const cls =
                  extractGradeClassFromCells(s.extraFields) ||
                  formatGradeRoomClass(s.gradeClass) ||
                  s.gradeClass;
                const fullName = extractFullNameFromCells(s.extraFields) || s.fullName;
                return (
                  <option key={s.studentId} value={s.studentId}>
                    {s.studentId} · {fullName} ({s.gender} · {cls})
                  </option>
                );
              })}
            </select>
          </div>

          <div>
            <label className="block text-[11px] font-medium text-slate-600 mb-1">
              គន្លងអប់រំ (សម្រាប់កត់ត្រា Sheet)
            </label>
            <select
              value={sheetPathway}
              onChange={(e) => setSheetPathway(e.target.value)}
              className="w-full px-2.5 py-1.5 text-xs border border-slate-300 rounded-lg bg-white"
            >
              <option value="គន្លងវិទ្យាសាស្ត្រ">គន្លងវិទ្យាសាស្ត្រ</option>
              <option value="គន្លងវិទ្យាសាស្ត្រសង្គម">គន្លងវិទ្យាសាស្ត្រសង្គម</option>
              <option value="គន្លងវិជ្ជាជីវៈ">គន្លងវិជ្ជាជីវៈ</option>
              <option value="មិនទាន់កំណត់ (ថ្នាក់ទី៧-៩)">មិនទាន់កំណត់ (ថ្នាក់ទី៧-៩)</option>
            </select>
          </div>

          <div className="grid grid-cols-2 gap-1.5">
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">អាណាព្យាបាល</label>
              <select
                value={sheetParentSigned}
                onChange={(e) => setSheetParentSigned(e.target.value)}
                className="w-full px-2 py-1.5 text-xs border border-slate-300 rounded-lg bg-white"
              >
                <option value="មាន (✓)">មាន (✓)</option>
                <option value="មិនទាន់មាន">មិនទាន់</option>
              </select>
            </div>
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">គគថ</label>
              <select
                value={sheetCctSigned}
                onChange={(e) => setSheetCctSigned(e.target.value)}
                className="w-full px-2 py-1.5 text-xs border border-slate-300 rounded-lg bg-white"
              >
                <option value="មាន (✓)">មាន (✓)</option>
                <option value="មិនទាន់មាន">មិនទាន់</option>
              </select>
            </div>
          </div>
        </div>
      </div>

      {/* Exact Official MoEYS A4 Portrait Document Canvas (ឧបសម្ព័ន្ធ ១.១ — ទំព័រ ១៣–១៤) */}
      <div className="mx-auto max-w-[820px] bg-white border border-slate-300 rounded-lg shadow-xs px-6 sm:px-10 py-7 text-[13px] leading-relaxed text-slate-900">
        <div className="text-center font-bold text-base">ឧបសម្ព័ន្ធ</div>
        <div className="text-right text-xs font-semibold text-slate-800 -mt-1">ឧបសម្ព័ន្ធ ១.១</div>

        <div className="text-center font-bold text-sm leading-snug mt-1">
          <p>ព្រះរាជាណាចក្រកម្ពុជា</p>
          <p>ជាតិ សាសនា ព្រះមហាក្សត្រ</p>
        </div>

        <h1 className="text-center text-lg font-bold text-slate-950 my-2.5">
          កាលវិភាគរៀនពេញមួយថ្ងៃ
        </h1>

        {/* 5 Official Inline Metadata Lines */}
        <div className="space-y-1.5 mb-3 text-[13px]">
          <div className="flex flex-wrap items-baseline gap-x-2 gap-y-1">
            <span>ខែ៖</span>
            <input
              type="text"
              value={form.month}
              onChange={(e) => updateField('month', e.target.value)}
              aria-label="ខែ"
              className="w-32 border-b border-dotted border-slate-500 bg-transparent px-1 focus:outline-none focus:border-blue-700"
            />
            <span>ឆ្នាំ៖</span>
            <input
              type="text"
              value={form.year}
              onChange={(e) => updateField('year', e.target.value)}
              aria-label="ឆ្នាំ"
              className="w-20 border-b border-dotted border-slate-500 bg-transparent px-1 focus:outline-none focus:border-blue-700"
            />
          </div>

          <div className="flex flex-wrap items-baseline gap-x-2 gap-y-1">
            <span>សាលារៀន៖</span>
            <input
              type="text"
              value={form.schoolName}
              onChange={(e) => updateField('schoolName', e.target.value)}
              aria-label="សាលារៀន"
              className="flex-1 min-w-[160px] max-w-[340px] border-b border-dotted border-slate-500 bg-transparent px-1 focus:outline-none focus:border-blue-700"
            />
            <span>ថ្នាក់ទី៖</span>
            <input
              type="text"
              value={form.gradeClass}
              onChange={(e) => updateField('gradeClass', e.target.value)}
              aria-label="ថ្នាក់ទី"
              className="w-24 border-b border-dotted border-slate-500 bg-transparent px-1 focus:outline-none focus:border-blue-700"
            />
          </div>

          <div className="flex flex-wrap items-baseline gap-x-2 gap-y-1">
            <span>ឈ្មោះសិស្ស៖</span>
            <input
              type="text"
              value={form.studentName}
              onChange={(e) => updateField('studentName', e.target.value)}
              aria-label="ឈ្មោះសិស្ស"
              className="w-44 border-b border-dotted border-slate-500 bg-transparent px-1 font-medium focus:outline-none focus:border-blue-700"
            />
            <span>ភេទ៖</span>
            <input
              type="text"
              value={form.studentGender}
              onChange={(e) => updateField('studentGender', e.target.value)}
              aria-label="ភេទសិស្ស"
              className="w-16 text-center border-b border-dotted border-slate-500 bg-transparent px-1 focus:outline-none focus:border-blue-700"
            />
            <span>លេខទូរស័ព្ទ៖</span>
            <input
              type="text"
              value={form.studentPhone}
              onChange={(e) => updateField('studentPhone', e.target.value)}
              aria-label="លេខទូរស័ព្ទសិស្ស"
              className="w-36 border-b border-dotted border-slate-500 bg-transparent px-1 focus:outline-none focus:border-blue-700"
            />
          </div>

          <div className="flex flex-wrap items-baseline gap-x-2 gap-y-1">
            <span>ឈ្មោះគ្រូទទួលបន្ទុកថ្នាក់៖</span>
            <input
              type="text"
              value={form.teacherName}
              onChange={(e) => updateField('teacherName', e.target.value)}
              aria-label="ឈ្មោះគ្រូទទួលបន្ទុកថ្នាក់"
              className="w-44 border-b border-dotted border-slate-500 bg-transparent px-1 focus:outline-none focus:border-blue-700"
            />
            <span>ភេទ៖</span>
            <input
              type="text"
              value={form.teacherGender}
              onChange={(e) => updateField('teacherGender', e.target.value)}
              aria-label="ភេទគ្រូ"
              className="w-16 text-center border-b border-dotted border-slate-500 bg-transparent px-1 focus:outline-none focus:border-blue-700"
            />
            <span>លេខទូរស័ព្ទ៖</span>
            <input
              type="text"
              value={form.teacherPhone}
              onChange={(e) => updateField('teacherPhone', e.target.value)}
              aria-label="លេខទូរស័ព្ទគ្រូ"
              className="w-36 border-b border-dotted border-slate-500 bg-transparent px-1 focus:outline-none focus:border-blue-700"
            />
          </div>

          <div className="flex flex-wrap items-baseline gap-x-2 gap-y-1">
            <span>ឈ្មោះមាតាបិតាឬអ្នកអាណាព្យាបាល៖</span>
            <input
              type="text"
              value={form.parentName}
              onChange={(e) => updateField('parentName', e.target.value)}
              aria-label="ឈ្មោះមាតាបិតាឬអ្នកអាណាព្យាបាល"
              className="flex-1 min-w-[160px] border-b border-dotted border-slate-500 bg-transparent px-1 focus:outline-none focus:border-blue-700"
            />
            <span>ភេទ៖</span>
            <input
              type="text"
              value={form.parentGender}
              onChange={(e) => updateField('parentGender', e.target.value)}
              aria-label="ភេទមាតាបិតា"
              className="w-16 text-center border-b border-dotted border-slate-500 bg-transparent px-1 focus:outline-none focus:border-blue-700"
            />
            <span>លេខទូរស័ព្ទ៖</span>
            <input
              type="text"
              value={form.parentPhone}
              onChange={(e) => updateField('parentPhone', e.target.value)}
              aria-label="លេខទូរស័ព្ទមាតាបិតា"
              className="w-36 border-b border-dotted border-slate-500 bg-transparent px-1 focus:outline-none focus:border-blue-700"
            />
          </div>
        </div>

        {/* Official 3-Row Merged Schedule Table (Days as Rows, 6 Time Slots + ផ្សេងៗ as Columns) */}
        <div className="overflow-x-auto">
          <table className="w-full border-collapse table-fixed text-xs text-center">
            <colgroup>
              <col className="w-[12%]" />
              <col className="w-[10%]" />
              <col className="w-[10%]" />
              <col className="w-[10%]" />
              <col className="w-[10%]" />
              <col className="w-[10%]" />
              <col className="w-[10%]" />
              <col className="w-[28%]" />
            </colgroup>
            <thead>
              <tr className="bg-slate-50 font-semibold text-slate-900">
                <th rowSpan={3} className="border border-slate-700 px-1.5 py-2">
                  ថ្ងៃ
                </th>
                <th colSpan={6} className="border border-slate-700 px-2 py-1.5 leading-snug">
                  សិស្សអាចបំពេញលេខបង្ហាញសកម្មភាពគោលមាននៅខាងក្រោមតារាង
                  <br />
                  (ក្នុងកូឡោនតាមថ្ងៃនិងពេលវេលា)
                </th>
                <th className="border border-slate-700 px-2 py-1.5 leading-snug">
                  ក្នុងករណីចាំបាច់សិស្សអាចសរសេរពន្យល់ឬបញ្ជាក់បន្ថែមនៅក្នុងកូឡោនផ្សេងៗខាងក្រោម
                </th>
              </tr>
              <tr className="bg-slate-50 font-semibold text-slate-900">
                <th colSpan={2} className="border border-slate-700 py-1">ព្រឹក</th>
                <th colSpan={2} className="border border-slate-700 py-1">រសៀល</th>
                <th colSpan={2} className="border border-slate-700 py-1">យប់</th>
                <th rowSpan={2} className="border border-slate-700 py-1">ផ្សេងៗ</th>
              </tr>
              <tr className="bg-slate-50 font-semibold text-slate-900 text-[11px]">
                <th className="border border-slate-700 py-1">ម៉ោង<br />០៥-០៧</th>
                <th className="border border-slate-700 py-1">ម៉ោង<br />០៧-១១</th>
                <th className="border border-slate-700 py-1">ម៉ោង<br />១១-០១</th>
                <th className="border border-slate-700 py-1">ម៉ោង<br />០១-០៥</th>
                <th className="border border-slate-700 py-1">ម៉ោង<br />០៥-០៧</th>
                <th className="border border-slate-700 py-1">ម៉ោង<br />០៧-០៩</th>
              </tr>
            </thead>
            <tbody>
              {form.rows.map((row, dayIdx) => (
                <tr key={row.dayKm}>
                  <th className="border border-slate-700 bg-slate-50/60 font-semibold py-1.5 px-1">
                    {row.dayKm}
                  </th>
                  {(['m1', 'm2', 'a1', 'a2', 'e1', 'e2'] as const).map((slotKey) => (
                    <td key={slotKey} className="border border-slate-700 p-0 bg-blue-50/25">
                      <input
                        type="text"
                        value={row[slotKey]}
                        onChange={(e) => updateCell(dayIdx, slotKey, e.target.value)}
                        aria-label={`ថ្ងៃ${row.dayKm} ${slotKey}`}
                        className="w-full h-8 px-1 text-center text-xs bg-transparent focus:bg-blue-50 focus:outline-none"
                      />
                    </td>
                  ))}
                  <td className="border border-slate-700 p-0 bg-blue-50/25">
                    <input
                      type="text"
                      value={row.other}
                      onChange={(e) => updateCell(dayIdx, 'other', e.target.value)}
                      aria-label={`ថ្ងៃ${row.dayKm} ផ្សេងៗ`}
                      className="w-full h-8 px-2 text-left text-xs bg-transparent focus:bg-blue-50 focus:outline-none"
                    />
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        {/* Official 12-Activity Legend (3 Categories) */}
        <div className="mt-4 space-y-1.5 text-xs leading-relaxed text-slate-800">
          <p className="font-bold text-slate-950">សម្គាល់៖</p>
          {ACTIVITY_LEGEND_GROUPS.map((grp) => (
            <div key={grp.heading} className="space-y-0.5 pt-1">
              <p className="font-bold text-slate-900">{grp.heading}</p>
              {grp.items.map((item) => (
                <p key={item} className="pl-1">
                  {item}
                </p>
              ))}
            </div>
          ))}
        </div>

        {/* Official 2×2 Signature Grid (Page 14 of Appendix 1.1) */}
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-x-8 gap-y-6 text-center mt-6 pt-4 border-t border-slate-200 text-xs">
          {(
            [
              { key: 'sigStudent', label: 'ហត្ថលេខា និងឈ្មោះសិស្សរៀបចំ' },
              { key: 'sigTeacher', label: 'ហត្ថលេខា និងឈ្មោះគ្រូទទួលបន្ទុកថ្នាក់' },
              { key: 'sigParent', label: 'ហត្ថលេខា និងឈ្មោះអ្នកអាណាព្យាបាល' },
              { key: 'sigCct', label: 'ប្រធាន គគថ' },
            ] as const
          ).map(({ key, label }) => {
            const sig = form[key];
            return (
              <div key={key} className="space-y-1.5">
                <div className="flex items-baseline justify-center gap-1 flex-wrap">
                  <span>ថ្ងៃទី</span>
                  <input
                    type="text"
                    value={sig.day}
                    onChange={(e) => updateSig(key, 'day', e.target.value)}
                    aria-label={`${label} ថ្ងៃទី`}
                    className="w-10 text-center border-b border-dotted border-slate-500 bg-transparent focus:outline-none"
                  />
                  <span>ខែ</span>
                  <input
                    type="text"
                    value={sig.month}
                    onChange={(e) => updateSig(key, 'month', e.target.value)}
                    aria-label={`${label} ខែ`}
                    className="w-14 text-center border-b border-dotted border-slate-500 bg-transparent focus:outline-none"
                  />
                  <span>ឆ្នាំ២០២</span>
                  <input
                    type="text"
                    value={sig.yearDigit}
                    onChange={(e) => updateSig(key, 'yearDigit', e.target.value)}
                    aria-label={`${label} ឆ្នាំ`}
                    className="w-6 text-center border-b border-dotted border-slate-500 bg-transparent focus:outline-none"
                  />
                </div>
                <p className="font-semibold text-slate-900">{label}</p>
                <div className="pt-8">
                  <input
                    type="text"
                    value={sig.name}
                    onChange={(e) => updateSig(key, 'name', e.target.value)}
                    aria-label={`ឈ្មោះ ${label}`}
                    className="w-48 text-center border-b border-dotted border-slate-500 bg-transparent focus:outline-none"
                  />
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
};
