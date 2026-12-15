import * as XLSX from 'xlsx';
import { SchoolProfile } from '../types/governance';

export interface AppendixExportMetaRow {
  label: string;
  value: string;
}

export interface AppendixExportColumn {
  key: string;
  label: string;
  hints?: string[];
  width?: number;
  align?: 'left' | 'center' | 'right';
}

export interface AppendixExcelTableOptions {
  filename: string;
  sheetName?: string;
  appendixCode: string;
  titleKm: string;
  subtitleKm?: string;
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  metaRows?: AppendixExportMetaRow[];
  columns: AppendixExportColumn[];
  rows: Array<Record<string, string | number>>;
  footerSummaryRows?: Array<Array<string | number>>;
  signatureRoles?: string[];
  isTemplateOnly?: boolean;
}

export interface AppendixPdfSection {
  heading?: string;
  kind: 'table' | 'kv' | 'text';
  columns?: AppendixExportColumn[];
  rows?: Array<Record<string, string | number>>;
  kvItems?: Array<{ label: string; value: string }>;
  text?: string;
}

export interface AppendixPdfOptions {
  titleKm: string;
  subtitleKm?: string;
  appendixCode: string;
  bookLabel?: string;
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  orientation?: 'portrait' | 'landscape';
  metaRows?: AppendixExportMetaRow[];
  kpis?: Array<{ label: string; value: string }>;
  sections: AppendixPdfSection[];
  signatureRoles?: string[];
  dateText?: string;
}

function sanitizeSheetName(name: string): string {
  const cleaned = name.replace(/[\\/?*[\]:]/g, '').trim();
  return (cleaned || 'Appendix').slice(0, 31);
}

function sanitizeFilename(name: string): string {
  return name.replace(/[\\/:*?"<>|]/g, '_').replace(/\s+/g, '_');
}

function escapeHtml(val: string | number | undefined | null): string {
  return String(val ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function buildOfficialSchoolLines(schoolTitle: string, schoolProfile?: SchoolProfile) {
  const schoolName = schoolProfile?.schoolName || schoolTitle || 'សាលារៀន';
  const province = schoolProfile?.province ? `មន្ទីរអប់រំ យុវជន និងកីឡា ${schoolProfile.province}` : 'ក្រសួងអប់រំ យុវជន និងកីឡា';
  const district = schoolProfile?.district ? `ការិយាល័យអប់រំ យុវជន និងកីឡា ${schoolProfile.district}` : '';
  const academicYear = schoolProfile?.academicYear || '';
  return { schoolName, province, district, academicYear };
}

// =========================================================================
// 1. Official MoEYS Appendix Excel (.xlsx) Export
// =========================================================================

export function exportTableToAppendixExcel(options: AppendixExcelTableOptions): void {
  const {
    filename,
    sheetName,
    appendixCode,
    titleKm,
    subtitleKm,
    schoolTitle,
    schoolProfile,
    metaRows = [],
    columns,
    rows,
    footerSummaryRows = [],
    signatureRoles = ['បានឃើញ និងឯកភាព (នាយកសាលា)', 'អ្នករៀបចំរបាយការណ៍ / គ្រូបង្រៀន'],
    isTemplateOnly = false,
  } = options;

  const colCount = Math.max(columns.length, 4);
  const { schoolName, province, district, academicYear } = buildOfficialSchoolLines(
    schoolTitle,
    schoolProfile
  );

  const aoa: Array<Array<string | number>> = [];
  const merges: XLSX.Range[] = [];

  const pushMergedCenter = (text: string) => {
    const r = aoa.length;
    aoa.push([text]);
    merges.push({ s: { r, c: 0 }, e: { r, c: colCount - 1 } });
  };

  // Official MoEYS Cambodia Appendix Header Block
  pushMergedCenter('ព្រះរាជាណាចក្រកម្ពុជា');
  pushMergedCenter('ជាតិ សាសនា ព្រះមហាក្សត្រ');
  pushMergedCenter(
    [province, district, schoolName, academicYear ? `ឆ្នាំសិក្សា ${academicYear}` : '']
      .filter(Boolean)
      .join(' · ')
  );
  pushMergedCenter(`${appendixCode} — ${titleKm}`);
  if (subtitleKm) {
    pushMergedCenter(subtitleKm);
  }

  // Optional context metadata rows
  if (metaRows.length > 0) {
    aoa.push([]);
    metaRows.forEach((m) => {
      aoa.push([m.label, m.value]);
    });
  }

  aoa.push([]);

  // Table Headers (exact Appendix column titles for 100% accurate round-trip import)
  aoa.push(columns.map((c) => c.label));

  if (isTemplateOnly) {
    // Include 3 empty ready-to-fill rows
    for (let i = 0; i < 3; i++) {
      aoa.push(columns.map(() => ''));
    }
  } else {
    rows.forEach((row) => {
      aoa.push(columns.map((c) => row[c.key] ?? ''));
    });
  }

  if (footerSummaryRows.length > 0 && !isTemplateOnly) {
    aoa.push([]);
    footerSummaryRows.forEach((fr) => aoa.push(fr));
  }

  // Signature Footer (only on populated exports, omitted on blank templates so users can append freely)
  if (!isTemplateOnly && signatureRoles.length > 0) {
    aoa.push([]);
    const today = new Date().toISOString().slice(0, 10);
    pushMergedCenter(`កាលបរិច្ឆេទ៖ ${today}`);
    const sigRow: string[] = Array(colCount).fill('');
    if (signatureRoles.length === 1) {
      sigRow[0] = signatureRoles[0];
    } else if (signatureRoles.length === 2) {
      sigRow[0] = signatureRoles[0];
      sigRow[Math.max(1, colCount - 2)] = signatureRoles[1];
    } else {
      sigRow[0] = signatureRoles[0];
      sigRow[Math.floor(colCount / 2)] = signatureRoles[1];
      sigRow[colCount - 1] = signatureRoles[2];
    }
    aoa.push(sigRow);
  }

  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!merges'] = merges;
  ws['!cols'] = columns.map((c) => ({
    wch: c.width || Math.min(Math.max(c.label.length + 6, 16), 36),
  }));

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sanitizeSheetName(sheetName || appendixCode));
  const outName = sanitizeFilename(filename.endsWith('.xlsx') ? filename : `${filename}.xlsx`);
  XLSX.writeFile(wb, outName);
}

export function exportKeyValueFormToAppendixExcel(options: {
  filename: string;
  appendixCode: string;
  titleKm: string;
  subtitleKm?: string;
  schoolTitle: string;
  schoolProfile?: SchoolProfile;
  fields: Array<{ key: string; label: string; value: string }>;
  signatureRoles?: string[];
}): void {
  exportTableToAppendixExcel({
    filename: options.filename,
    sheetName: options.appendixCode,
    appendixCode: options.appendixCode,
    titleKm: options.titleKm,
    subtitleKm: options.subtitleKm,
    schoolTitle: options.schoolTitle,
    schoolProfile: options.schoolProfile,
    columns: [
      { key: 'order', label: 'ល.រ', width: 8 },
      { key: 'fieldKey', label: 'កូដប្រអប់', width: 22 },
      { key: 'fieldLabel', label: 'បរិយាយ / ចំណុចក្នុងឧបសម្ព័ន្ធ', width: 42 },
      { key: 'fieldValue', label: 'ខ្លឹមសារ / ទិន្នន័យបំពេញ', width: 48 },
    ],
    rows: options.fields.map((f, idx) => ({
      order: idx + 1,
      fieldKey: f.key,
      fieldLabel: f.label,
      fieldValue: f.value,
    })),
    signatureRoles: options.signatureRoles,
  });
}

// =========================================================================
// 2. Smart Excel (.xlsx / .xls / .csv) Reader & Appendix Round-Trip Parser
// =========================================================================

export async function readExcelFileRows(
  file: File
): Promise<{ sheetName: string; allRows: string[][] }> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
  const firstSheetName = wb.SheetNames[0];
  if (!firstSheetName) {
    throw new Error('ឯកសារ Excel នេះមិនមានសន្លឹកទិន្នន័យទេ។');
  }
  const ws = wb.Sheets[firstSheetName];
  const raw = XLSX.utils.sheet_to_json<Array<string | number | boolean | null | undefined>>(ws, {
    header: 1,
    raw: false,
    defval: '',
  });
  const allRows = raw.map((row) =>
    Array.isArray(row) ? row.map((cell) => String(cell ?? '').trim()) : []
  );
  return { sheetName: firstSheetName, allRows };
}

const FOOTER_STOP_MARKERS = [
  'បានឃើញ និងឯកភាព',
  'នាយកសាលា',
  'ហត្ថលេខា',
  'កាលបរិច្ឆេទ៖',
  'អ្នករៀបចំរបាយការណ៍',
];

function normalizeHeaderText(val: string): string {
  return val
    .trim()
    .toLowerCase()
    .replace(/[\s\-_()[\]៖:.,/]+/g, '');
}

export function parseTableFromExcelRows(
  allRows: string[][],
  expectedColumns: AppendixExportColumn[]
): Array<Record<string, string>> {
  if (allRows.length === 0 || expectedColumns.length === 0) return [];

  // Scan top 25 rows to locate the best matching table header row (skips MoEYS official title block)
  let bestHeaderRowIdx = -1;
  let bestScore = 0;
  let bestColMap: Record<string, number> = {};

  const scanLimit = Math.min(allRows.length, 25);
  for (let r = 0; r < scanLimit; r++) {
    const row = allRows[r];
    if (!row || row.every((c) => !c)) continue;

    const colMap: Record<string, number> = {};
    let score = 0;

    expectedColumns.forEach((col) => {
      const candidates = [col.label, col.key, ...(col.hints || [])]
        .map(normalizeHeaderText)
        .filter(Boolean);

      for (let c = 0; c < row.length; c++) {
        const cellNorm = normalizeHeaderText(row[c] || '');
        if (!cellNorm) continue;
        if (candidates.some((cand) => cellNorm === cand || cellNorm.includes(cand) || cand.includes(cellNorm))) {
          if (colMap[col.key] === undefined) {
            colMap[col.key] = c;
            score += 1;
            break;
          }
        }
      }
    });

    if (score > bestScore) {
      bestScore = score;
      bestHeaderRowIdx = r;
      bestColMap = colMap;
    }
  }

  // Fallback: if headers were completely custom, use first non-empty row with >= 2 filled cells
  if (bestHeaderRowIdx === -1 || bestScore === 0) {
    bestHeaderRowIdx = allRows.findIndex((r) => r.filter(Boolean).length >= 2);
    if (bestHeaderRowIdx === -1) return [];
    bestColMap = {};
    expectedColumns.forEach((col, idx) => {
      bestColMap[col.key] = idx;
    });
  }

  const parsed: Array<Record<string, string>> = [];
  for (let r = bestHeaderRowIdx + 1; r < allRows.length; r++) {
    const row = allRows[r];
    if (!row || row.every((c) => !c)) continue;

    const joined = row.join(' ');
    if (FOOTER_STOP_MARKERS.some((marker) => joined.includes(marker))) {
      break;
    }

    const record: Record<string, string> = {};
    let anyVal = false;
    expectedColumns.forEach((col) => {
      const colIdx = bestColMap[col.key];
      const val = colIdx !== undefined ? (row[colIdx] || '').trim() : '';
      if (val) anyVal = true;
      record[col.key] = val;
    });

    if (anyVal) {
      parsed.push(record);
    }
  }

  return parsed;
}

export function parseKeyValueFormFromExcelRows(
  allRows: string[][],
  fields: Array<{ key: string; label: string }>
): Record<string, string> {
  const result: Record<string, string> = {};
  const byKey = new Map(fields.map((f) => [f.key.trim().toLowerCase(), f.key]));
  const byLabel = new Map(fields.map((f) => [normalizeHeaderText(f.label), f.key]));

  allRows.forEach((row) => {
    if (!row || row.length < 2) return;
    // Pattern A: [order, fieldKey, fieldLabel, fieldValue] (our exported format)
    if (row.length >= 4) {
      const kHit = byKey.get((row[1] || '').trim().toLowerCase());
      const lHit = byLabel.get(normalizeHeaderText(row[2] || ''));
      const matchedKey = kHit || lHit;
      if (matchedKey) {
        result[matchedKey] = (row[3] || '').trim();
        return;
      }
    }
    // Pattern B: [labelOrKey, value]
    const k0 = byKey.get((row[0] || '').trim().toLowerCase());
    const l0 = byLabel.get(normalizeHeaderText(row[0] || ''));
    const matched0 = k0 || l0;
    if (matched0 && row[1] !== undefined) {
      result[matched0] = (row[1] || '').trim();
    }
  });

  return result;
}

// =========================================================================
// 3. Official MoEYS Cambodia A4 PDF Exporter (Zero Broken Khmer Script!)
// Uses isolated hidden print iframe (never window.open) with full Khmer fonts
// =========================================================================

export function exportOfficialAppendixPdf(options: AppendixPdfOptions): void {
  const {
    titleKm,
    subtitleKm,
    appendixCode,
    bookLabel,
    schoolTitle,
    schoolProfile,
    orientation = 'portrait',
    metaRows = [],
    kpis = [],
    sections,
    signatureRoles = ['បានឃើញ និងឯកភាព\nនាយកសាលា', 'អ្នករៀបចំឯកសារ\nគ្រូបង្រៀន / លេខាធិការ'],
    dateText,
  } = options;

  const { schoolName, province, district, academicYear } = buildOfficialSchoolLines(
    schoolTitle,
    schoolProfile
  );
  const todayStr = dateText || new Date().toISOString().slice(0, 10);

  const kpiHtml =
    kpis.length > 0
      ? `<div class="kpi-grid" style="grid-template-columns: repeat(${Math.min(kpis.length, 4)}, 1fr);">
          ${kpis
            .map(
              (k) => `<div class="kpi-box">
                <div class="kpi-label">${escapeHtml(k.label)}</div>
                <div class="kpi-val">${escapeHtml(k.value)}</div>
              </div>`
            )
            .join('')}
        </div>`
      : '';

  const metaHtml =
    metaRows.length > 0
      ? `<div class="meta-grid">
          ${metaRows
            .map(
              (m) => `<div class="meta-item">
                <span class="meta-label">${escapeHtml(m.label)}៖</span>
                <span class="meta-val">${escapeHtml(m.value || '................................')}</span>
              </div>`
            )
            .join('')}
        </div>`
      : '';

  const sectionsHtml = sections
    .map((sec) => {
      const headingHtml = sec.heading
        ? `<h3 class="sec-heading">${escapeHtml(sec.heading)}</h3>`
        : '';
      if (sec.kind === 'table' && sec.columns) {
        const thead = sec.columns
          .map(
            (c) =>
              `<th style="text-align:${c.align || 'left'}">${escapeHtml(c.label)}</th>`
          )
          .join('');
        const tbody =
          sec.rows && sec.rows.length > 0
            ? sec.rows
                .map(
                  (r) =>
                    `<tr>${sec
                      .columns!.map(
                        (c) =>
                          `<td style="text-align:${c.align || 'left'}">${escapeHtml(
                            r[c.key] ?? ''
                          )}</td>`
                      )
                      .join('')}</tr>`
                )
                .join('')
            : `<tr><td colspan="${sec.columns.length}" style="text-align:center;color:#64748b;padding:12px;">មិនទាន់មានទិន្នន័យកំណត់ត្រា</td></tr>`;
        return `<div class="sec-block">${headingHtml}<table><thead><tr>${thead}</tr></thead><tbody>${tbody}</tbody></table></div>`;
      }
      if (sec.kind === 'kv' && sec.kvItems) {
        const rows = sec.kvItems
          .map(
            (item, idx) => `<tr>
              <td style="width:36px;text-align:center;color:#475569;">${idx + 1}</td>
              <td style="width:38%;font-weight:600;background:#f8fafc;">${escapeHtml(item.label)}</td>
              <td style="white-space:pre-wrap;">${escapeHtml(item.value || '..................................................')}</td>
            </tr>`
          )
          .join('');
        return `<div class="sec-block">${headingHtml}<table><tbody>${rows}</tbody></table></div>`;
      }
      return `<div class="sec-block">${headingHtml}<div class="text-box">${escapeHtml(sec.text || '')}</div></div>`;
    })
    .join('');

  const sigHtml =
    signatureRoles.length > 0
      ? `<div class="sig-date">ថ្ងៃទី ........ ខែ ................ ឆ្នាំ ២០២៦ &nbsp; (${escapeHtml(todayStr)})</div>
        <div class="sig-grid" style="grid-template-columns: repeat(${signatureRoles.length}, 1fr);">
          ${signatureRoles
            .map(
              (role) => `<div class="sig-col">
                <div class="sig-title">${escapeHtml(role).replace(/\n/g, '<br/>')}</div>
                <div class="sig-space"></div>
                <div class="sig-line">ហត្ថលេខា និងឈ្មោះ</div>
              </div>`
            )
            .join('')}
        </div>`
      : '';

  const html = `<!DOCTYPE html>
<html lang="km">
<head>
  <meta charset="UTF-8" />
  <title>${escapeHtml(appendixCode)} - ${escapeHtml(titleKm)}</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Battambang:wght@400;700&family=Noto+Sans+Khmer:wght@400;600;700&display=swap" rel="stylesheet">
  <style>
    @page { size: A4 ${orientation}; margin: 13mm 14mm; }
    * { box-sizing: border-box; }
    body {
      font-family: 'Noto Sans Khmer', 'Battambang', sans-serif;
      color: #0f172a;
      font-size: 11px;
      line-height: 1.55;
      margin: 0;
      padding: 0;
      background: #ffffff;
    }
    .kingdom { text-align: center; margin-bottom: 10px; }
    .kingdom .k1 { font-size: 13px; font-weight: 700; }
    .kingdom .k2 { font-size: 12px; font-weight: 700; }
    .kingdom .motto-line { width: 110px; height: 2px; background: #1e3a8a; margin: 4px auto 0; }
    .inst-row { display: flex; justify-content: space-between; align-items: flex-start; gap: 16px; margin-bottom: 12px; border-bottom: 1.5px solid #1e3a8a; padding-bottom: 8px; }
    .inst-left { font-size: 10.5px; line-height: 1.5; }
    .inst-left .school-name { font-weight: 700; font-size: 11.5px; color: #0f172a; }
    .inst-right { text-align: right; }
    .appendix-tag { display: inline-block; border: 1.5px solid #1e3a8a; color: #1e3a8a; font-weight: 700; font-size: 10.5px; padding: 2px 8px; border-radius: 4px; }
    .book-label { font-size: 10px; color: #475569; margin-top: 3px; }
    .doc-title { text-align: center; margin: 10px 0 12px; }
    .doc-title h1 { font-size: 14px; font-weight: 700; margin: 0; color: #0f172a; }
    .doc-title p { font-size: 10.5px; color: #475569; margin: 3px 0 0; }
    .meta-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 6px 18px; background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 6px; padding: 8px 12px; margin-bottom: 12px; font-size: 10.5px; }
    .meta-label { font-weight: 600; color: #334155; }
    .meta-val { color: #0f172a; margin-left: 4px; }
    .kpi-grid { display: grid; gap: 8px; margin-bottom: 12px; }
    .kpi-box { border: 1px solid #cbd5e1; border-radius: 6px; padding: 7px 10px; background: #f8fafc; }
    .kpi-label { font-size: 9.5px; color: #475569; }
    .kpi-val { font-size: 14px; font-weight: 700; color: #1e3a8a; margin-top: 2px; }
    .sec-block { margin-bottom: 12px; }
    .sec-heading { font-size: 11.5px; font-weight: 700; color: #1e3a8a; margin: 0 0 6px; }
    table { width: 100%; border-collapse: collapse; font-size: 10px; }
    th, td { border: 1px solid #94a3b8; padding: 5px 6px; vertical-align: top; word-break: break-word; }
    th { background: #eff6ff; color: #1e3a8a; font-weight: 700; }
    tr { page-break-inside: avoid; }
    .text-box { border: 1px solid #cbd5e1; border-radius: 6px; padding: 8px 10px; white-space: pre-wrap; min-height: 44px; font-size: 10.5px; }
    .sig-date { text-align: right; font-size: 10.5px; margin-top: 16px; color: #334155; }
    .sig-grid { display: grid; gap: 20px; margin-top: 10px; page-break-inside: avoid; }
    .sig-col { text-align: center; }
    .sig-title { font-weight: 700; font-size: 10.5px; line-height: 1.45; }
    .sig-space { height: 48px; }
    .sig-line { font-size: 9.5px; color: #64748b; border-top: 1px dotted #94a3b8; display: inline-block; padding-top: 3px; min-width: 130px; }
  </style>
</head>
<body>
  <div class="kingdom">
    <div class="k1">ព្រះរាជាណាចក្រកម្ពុជា</div>
    <div class="k2">ជាតិ សាសនា ព្រះមហាក្សត្រ</div>
    <div class="motto-line"></div>
  </div>
  <div class="inst-row">
    <div class="inst-left">
      <div>${escapeHtml(province)}</div>
      ${district ? `<div>${escapeHtml(district)}</div>` : ''}
      <div class="school-name">${escapeHtml(schoolName)}</div>
      ${academicYear ? `<div>ឆ្នាំសិក្សា៖ ${escapeHtml(academicYear)}</div>` : ''}
    </div>
    <div class="inst-right">
      <div class="appendix-tag">${escapeHtml(appendixCode)}</div>
      ${bookLabel ? `<div class="book-label">${escapeHtml(bookLabel)}</div>` : ''}
    </div>
  </div>
  <div class="doc-title">
    <h1>${escapeHtml(titleKm)}</h1>
    ${subtitleKm ? `<p>${escapeHtml(subtitleKm)}</p>` : ''}
  </div>
  ${metaHtml}
  ${kpiHtml}
  ${sectionsHtml}
  ${sigHtml}
</body>
</html>`;

  const iframe = document.createElement('iframe');
  iframe.style.position = 'fixed';
  iframe.style.right = '0';
  iframe.style.bottom = '0';
  iframe.style.width = '0';
  iframe.style.height = '0';
  iframe.style.border = '0';
  iframe.setAttribute('aria-hidden', 'true');
  document.body.appendChild(iframe);

  const doc = iframe.contentDocument || iframe.contentWindow?.document;
  if (!doc || !iframe.contentWindow) {
    document.body.removeChild(iframe);
    return;
  }

  doc.open();
  doc.write(html);
  doc.close();

  const cleanup = () => {
    if (iframe.parentNode) {
      iframe.parentNode.removeChild(iframe);
    }
  };

  const triggerPrint = () => {
    try {
      iframe.contentWindow?.focus();
      iframe.contentWindow?.print();
    } finally {
      setTimeout(cleanup, 1500);
    }
  };

  if (doc.fonts && typeof doc.fonts.ready?.then === 'function') {
    Promise.race([doc.fonts.ready, new Promise((resolve) => setTimeout(resolve, 900))]).then(
      () => setTimeout(triggerPrint, 120)
    );
  } else {
    setTimeout(triggerPrint, 450);
  }
}
