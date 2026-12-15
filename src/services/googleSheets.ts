import {
  AttendanceRecord,
  AttendanceStatus,
  BookEntryRow,
  DailyReportRecord,
  GovernanceBookConfig,
  SavedWorkbookBookmark,
  SheetTabInfo,
  Source1ColumnDef,
  SpreadsheetSummary,
  StudentRecord,
  StudentStatus,
} from '../types/governance';
import { CORE_SHEET_NAMES, getAllRequiredSheetSpecs } from '../data/governanceBooks';

const SHEETS_BASE_URL = 'https://sheets.googleapis.com/v4/spreadsheets';
const BOOKMARKS_KEY = 'sg_sheet_bookmarks_v1';
const ACTIVE_SHEET_KEY = 'sg_active_sheet_id_v1';

export class SheetsApiError extends Error {
  status: number;
  apiStatus?: string;
  reason?: string;
  constructor(status: number, message: string, apiStatus?: string, reason?: string) {
    super(message);
    this.name = 'SheetsApiError';
    this.status = status;
    this.apiStatus = apiStatus;
    this.reason = reason;
  }
}

export interface DiagnosedSheetsError {
  titleKm: string;
  detailKm: string;
  actionType: 'reauth' | 'share' | 'convert_xlsx' | 'check_id' | 'generic';
  rawError: string;
}

export function diagnoseSheetsError(
  err: unknown,
  userEmail?: string,
  spreadsheetId?: string
): DiagnosedSheetsError {
  const emailLabel = userEmail || 'គណនី Google បច្ចុប្បន្ន';
  if (err instanceof SheetsApiError) {
    const raw = `HTTP ${err.status}${err.apiStatus ? ` (${err.apiStatus})` : ''}: ${err.message}`;
    const lowerMsg = err.message.toLowerCase();
    const lowerReason = (err.reason || '').toLowerCase();

    if (err.status === 401 || err.apiStatus === 'UNAUTHENTICATED') {
      return {
        titleKm: 'សម័យភ្ជាប់ Google Sheets បានផុតកំណត់ (401)',
        detailKm: 'សូមចុចប៊ូតុង «ផ្តល់សិទ្ធិ Google Sheets ម្តងទៀត» ដើម្បីទទួលសិទ្ធិអានឯកសារថ្មី។',
        actionType: 'reauth',
        rawError: raw,
      };
    }

    if (
      err.status === 403 &&
      (lowerMsg.includes('insufficient authentication scopes') ||
        lowerReason.includes('scope_insufficient'))
    ) {
      return {
        titleKm: 'មិនទាន់បានធីកសិទ្ធិអាន Google Sheets ពេលចូលគណនី (403)',
        detailKm:
          'សូមចុច «ផ្តល់សិទ្ធិ Google Sheets ម្តងទៀត» រួចធីក (✓) ប្រអប់ «See, edit, create, and delete all your Google Sheets spreadsheets» នៅលើផ្ទាំង Google។',
        actionType: 'reauth',
        rawError: raw,
      };
    }

    if (
      err.status === 400 &&
      (lowerMsg.includes('not supported for this document') ||
        err.apiStatus === 'FAILED_PRECONDITION')
    ) {
      return {
        titleKm: 'ឯកសារនេះជាប្រភេទ Excel (.xlsx) មិនមែន Google Sheet ដើមទេ (400)',
        detailKm:
          'Google Sheets API មិនអាចអានឯកសារ .xlsx ផ្ទាល់បានទេ។ សូមបើកឯកសារនេះក្នុង Google Sheets → ចុច File → Save as Google Sheets រួចចម្លង Sheet ID ថ្មីមកបិទភ្ជាប់។',
        actionType: 'convert_xlsx',
        rawError: raw,
      };
    }

    if (err.status === 403) {
      return {
        titleKm: `គណនី (${emailLabel}) មិនទាន់មានសិទ្ធិចូលមើល Sheet នេះទេ (403)`,
        detailKm: spreadsheetId
          ? `សូមបើកឯកសារ Google Sheet នេះ រួចចុច Share បន្ថែមអ៊ីមែល ${emailLabel} (Viewer ឬ Editor) — ឬចុច «ប្តូរគណនី / ផ្តល់សិទ្ធិម្តងទៀត» ដើម្បីចូលដោយគណនីដែលជាម្ចាស់ Sheet។`
          : `សូមពិនិត្យថាឯកសារ Google Sheet ត្រូវបាន Share ទៅកាន់ ${emailLabel} ឬចុច «ផ្តល់សិទ្ធិ Google Sheets ម្តងទៀត»។`,
        actionType: 'share',
        rawError: raw,
      };
    }

    if (err.status === 404 || err.apiStatus === 'NOT_FOUND') {
      return {
        titleKm: 'រកមិនឃើញឯកសារ Google Sheet ID នេះទេ (404)',
        detailKm:
          'សូមពិនិត្យឡើងវិញថា Sheet ID មិនខុសតួអក្សរ មិនត្រូវបានលុប និងគណនីដែលអ្នកចូលមានសិទ្ធិមើលឯកសារនេះ។',
        actionType: 'check_id',
        rawError: raw,
      };
    }

    if (err.status === 400 && lowerMsg.includes('unable to parse range')) {
      return {
        titleKm: 'ឈ្មោះសន្លឹក ឬទម្រង់ Range មិនត្រឹមត្រូវ (400)',
        detailKm:
          'សូមពិនិត្យឈ្មោះសន្លឹក និងទម្រង់ Range (ឧ. A1:J500 ឬ A4:M60) ឬទុកប្រអប់ Range ទំនេរដើម្បីអានទាំងមូល។',
        actionType: 'check_id',
        rawError: raw,
      };
    }

    return {
      titleKm: `មិនអាចភ្ជាប់ Google Sheets បានទេ (HTTP ${err.status})`,
      detailKm: err.message,
      actionType: 'generic',
      rawError: raw,
    };
  }

  const msg = err instanceof Error ? err.message : 'កំហុសបណ្តាញក្នុងការភ្ជាប់ទៅ Google Sheets';
  return {
    titleKm: 'មិនអាចភ្ជាប់ទៅ Google Sheets បានទេ',
    detailKm: msg,
    actionType: 'generic',
    rawError: msg,
  };
}

function quoteSheetName(name: string): string {
  const escaped = name.replace(/'/g, "''");
  return `'${escaped}'`;
}

async function sheetsFetch<T>(
  url: string,
  accessToken: string,
  options: RequestInit = {}
): Promise<T> {
  const res = await fetch(url, {
    ...options,
    headers: {
      Authorization: `Bearer ${accessToken}`,
      'Content-Type': 'application/json',
      ...(options.headers || {}),
    },
  });

  if (!res.ok) {
    let errorMessage = `កំហុស Google Sheets API (${res.status})`;
    let apiStatus: string | undefined;
    let reason: string | undefined;
    try {
      const errBody = await res.json();
      if (errBody?.error?.message) {
        errorMessage = errBody.error.message;
      }
      if (errBody?.error?.status) {
        apiStatus = String(errBody.error.status);
      }
      if (Array.isArray(errBody?.error?.details)) {
        const withReason = errBody.error.details.find(
          (d: { reason?: string }) => typeof d?.reason === 'string'
        );
        if (withReason?.reason) reason = withReason.reason;
      }
    } catch {
      // keep default error message
    }
    throw new SheetsApiError(res.status, errorMessage, apiStatus, reason);
  }

  return res.json() as Promise<T>;
}

export function extractSpreadsheetId(input: string): string | null {
  const cleaned = input.replace(/[\s\u200B-\u200D\uFEFF]+/g, '').trim();
  if (!cleaned) return null;
  const sheetUrlMatch = cleaned.match(/\/spreadsheets\/(?:u\/\d+\/)?d\/([a-zA-Z0-9-_]+)/);
  if (sheetUrlMatch && sheetUrlMatch[1]) {
    return sheetUrlMatch[1];
  }
  const driveUrlMatch = cleaned.match(/\/file\/(?:u\/\d+\/)?d\/([a-zA-Z0-9-_]+)/);
  if (driveUrlMatch && driveUrlMatch[1]) {
    return driveUrlMatch[1];
  }
  if (/^[a-zA-Z0-9-_]{20,}$/.test(cleaned)) {
    return cleaned;
  }
  return null;
}

export async function getSpreadsheetMetadata(
  accessToken: string,
  spreadsheetId: string
): Promise<SpreadsheetSummary> {
  const data = await sheetsFetch<{
    spreadsheetId: string;
    spreadsheetUrl: string;
    properties: { title: string };
    sheets: Array<{
      properties: {
        sheetId: number;
        title: string;
        gridProperties?: { rowCount?: number; columnCount?: number };
      };
    }>;
  }>(
    `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheetId)}?includeGridData=false&fields=spreadsheetId,spreadsheetUrl,properties.title,sheets(properties(sheetId,title,gridProperties))`,
    accessToken
  );

  const tabs: SheetTabInfo[] = (data.sheets || []).map((s) => ({
    sheetId: s.properties.sheetId,
    title: s.properties.title,
    rowCount: s.properties.gridProperties?.rowCount ?? 1000,
    columnCount: s.properties.gridProperties?.columnCount ?? 26,
  }));

  return {
    spreadsheetId: data.spreadsheetId,
    title: data.properties?.title || 'ឯកសារ Google Sheet',
    spreadsheetUrl:
      data.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${data.spreadsheetId}`,
    tabs,
  };
}

export async function createSchoolGovernanceWorkbook(
  accessToken: string,
  workbookTitle: string,
  books: GovernanceBookConfig[]
): Promise<SpreadsheetSummary> {
  const specs = getAllRequiredSheetSpecs(books);

  const createPayload = {
    properties: {
      title: workbookTitle,
      locale: 'km_KH',
    },
    sheets: specs.map((spec, idx) => ({
      properties: {
        sheetId: idx + 1,
        title: spec.sheetName,
        gridProperties: {
          frozenRowCount: 1,
          rowCount: 1000,
          columnCount: Math.max(spec.headers.length + 2, 10),
        },
      },
    })),
  };

  const created = await sheetsFetch<{
    spreadsheetId: string;
    spreadsheetUrl: string;
    properties: { title: string };
    sheets: Array<{
      properties: {
        sheetId: number;
        title: string;
        gridProperties?: { rowCount?: number; columnCount?: number };
      };
    }>;
  }>(SHEETS_BASE_URL, accessToken, {
    method: 'POST',
    body: JSON.stringify(createPayload),
  });

  // Populate Row 1 headers across all 15 sheets in one batch update
  const valueData = specs.map((spec) => ({
    range: `${quoteSheetName(spec.sheetName)}!A1`,
    values: [spec.headers],
  }));

  await sheetsFetch(
    `${SHEETS_BASE_URL}/${encodeURIComponent(created.spreadsheetId)}/values:batchUpdate`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        valueInputOption: 'USER_ENTERED',
        data: valueData,
      }),
    }
  );

  // Format header rows cleanly (navy header background, white bold text)
  const formatRequests = created.sheets.map((sheet) => ({
    repeatCell: {
      range: {
        sheetId: sheet.properties.sheetId,
        startRowIndex: 0,
        endRowIndex: 1,
      },
      cell: {
        userEnteredFormat: {
          backgroundColor: { red: 0.118, green: 0.227, blue: 0.541 },
          textFormat: {
            foregroundColor: { red: 1, green: 1, blue: 1 },
            bold: true,
          },
        },
      },
      fields: 'userEnteredFormat(backgroundColor,textFormat)',
    },
  }));

  await sheetsFetch(
    `${SHEETS_BASE_URL}/${encodeURIComponent(created.spreadsheetId)}:batchUpdate`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({ requests: formatRequests }),
    }
  );

  return {
    spreadsheetId: created.spreadsheetId,
    title: created.properties.title,
    spreadsheetUrl: created.spreadsheetUrl,
    tabs: created.sheets.map((s) => ({
      sheetId: s.properties.sheetId,
      title: s.properties.title,
      rowCount: s.properties.gridProperties?.rowCount ?? 1000,
      columnCount: s.properties.gridProperties?.columnCount ?? 15,
    })),
  };
}

export async function initializeMissingTabs(
  accessToken: string,
  spreadsheetId: string,
  missingSpecs: Array<{ sheetName: string; headers: string[] }>
): Promise<SpreadsheetSummary> {
  if (missingSpecs.length === 0) {
    return getSpreadsheetMetadata(accessToken, spreadsheetId);
  }

  const addSheetRequests = missingSpecs.map((spec) => ({
    addSheet: {
      properties: {
        title: spec.sheetName,
        gridProperties: {
          frozenRowCount: 1,
          rowCount: 1000,
          columnCount: Math.max(spec.headers.length + 2, 10),
        },
      },
    },
  }));

  const batchRes = await sheetsFetch<{
    replies: Array<{ addSheet?: { properties: { sheetId: number; title: string } } }>;
  }>(`${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheetId)}:batchUpdate`, accessToken, {
    method: 'POST',
    body: JSON.stringify({ requests: addSheetRequests }),
  });

  // Write headers to the newly added tabs
  const valueData = missingSpecs.map((spec) => ({
    range: `${quoteSheetName(spec.sheetName)}!A1`,
    values: [spec.headers],
  }));

  await sheetsFetch(
    `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheetId)}/values:batchUpdate`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        valueInputOption: 'USER_ENTERED',
        data: valueData,
      }),
    }
  );

  // Format new headers
  const formatRequests = (batchRes.replies || [])
    .filter((r) => r.addSheet?.properties?.sheetId !== undefined)
    .map((r) => ({
      repeatCell: {
        range: {
          sheetId: r.addSheet!.properties.sheetId,
          startRowIndex: 0,
          endRowIndex: 1,
        },
        cell: {
          userEnteredFormat: {
            backgroundColor: { red: 0.118, green: 0.227, blue: 0.541 },
            textFormat: {
              foregroundColor: { red: 1, green: 1, blue: 1 },
              bold: true,
            },
          },
        },
        fields: 'userEnteredFormat(backgroundColor,textFormat)',
      },
    }));

  if (formatRequests.length > 0) {
    await sheetsFetch(
      `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        body: JSON.stringify({ requests: formatRequests }),
      }
    );
  }

  return getSpreadsheetMetadata(accessToken, spreadsheetId);
}

export async function batchReadSheets(
  accessToken: string,
  spreadsheetId: string,
  sheetNames: string[]
): Promise<Record<string, string[][]>> {
  if (sheetNames.length === 0) return {};

  const params = new URLSearchParams();
  sheetNames.forEach((name) => {
    params.append('ranges', quoteSheetName(name));
  });

  const data = await sheetsFetch<{
    valueRanges?: Array<{ range: string; values?: string[][] }>;
  }>(
    `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheetId)}/values:batchGet?${params.toString()}`,
    accessToken
  );

  const result: Record<string, string[][]> = {};
  sheetNames.forEach((name, index) => {
    result[name] = data.valueRanges?.[index]?.values || [];
  });
  return result;
}

export async function readSheetRange(
  accessToken: string,
  spreadsheetId: string,
  sheetName: string,
  a1Range?: string
): Promise<{ resolvedRange: string; values: string[][] }> {
  const cleaned = (a1Range || '').trim();
  const fullRange = cleaned
    ? cleaned.includes('!')
      ? cleaned
      : `${quoteSheetName(sheetName)}!${cleaned}`
    : quoteSheetName(sheetName);

  const data = await sheetsFetch<{ range?: string; values?: string[][] }>(
    `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheetId)}/values/${encodeURIComponent(fullRange)}`,
    accessToken
  );

  return {
    resolvedRange: data.range || fullRange,
    values: data.values || [],
  };
}

export async function appendRows(
  accessToken: string,
  spreadsheetId: string,
  sheetName: string,
  rows: Array<Array<string | number>>
): Promise<void> {
  const range = encodeURIComponent(`${quoteSheetName(sheetName)}!A1`);
  await sheetsFetch(
    `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheetId)}/values/${range}:append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({ values: rows }),
    }
  );
}

export async function updateRow(
  accessToken: string,
  spreadsheetId: string,
  sheetName: string,
  rowNumber: number,
  values: Array<string | number>
): Promise<void> {
  const range = encodeURIComponent(`${quoteSheetName(sheetName)}!A${rowNumber}`);
  await sheetsFetch(
    `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheetId)}/values/${range}?valueInputOption=USER_ENTERED`,
    accessToken,
    {
      method: 'PUT',
      body: JSON.stringify({ values: [values] }),
    }
  );
}

export async function deleteRow(
  accessToken: string,
  spreadsheetId: string,
  sheetId: number,
  rowNumber: number
): Promise<void> {
  await sheetsFetch(
    `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({
        requests: [
          {
            deleteDimension: {
              range: {
                sheetId,
                dimension: 'ROWS',
                startIndex: rowNumber - 1,
                endIndex: rowNumber,
              },
            },
          },
        ],
      }),
    }
  );
}

export async function updateSheetHeaders(
  accessToken: string,
  spreadsheetId: string,
  sheetName: string,
  headers: string[]
): Promise<void> {
  await updateRow(accessToken, spreadsheetId, sheetName, 1, headers);
}

export async function syncStudentsTabWithExactColumns(
  accessToken: string,
  spreadsheet: SpreadsheetSummary,
  columns: Source1ColumnDef[],
  students: Array<Omit<StudentRecord, 'rowNumber'>>
): Promise<SpreadsheetSummary> {
  const sheetName = CORE_SHEET_NAMES.STUDENTS;
  const headerLabels = columns.map((c) => c.label);
  const requiredCols = Math.max(headerLabels.length + 2, 10);
  const requiredRows = Math.max(students.length + 50, 1000);

  let existingTab = spreadsheet.tabs.find((t) => t.title === sheetName);
  let targetSheetId: number | undefined = existingTab?.sheetId;

  if (!existingTab) {
    const addRes = await sheetsFetch<{
      replies?: Array<{ addSheet?: { properties: { sheetId: number; title: string } } }>;
    }>(`${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheet.spreadsheetId)}:batchUpdate`, accessToken, {
      method: 'POST',
      body: JSON.stringify({
        requests: [
          {
            addSheet: {
              properties: {
                title: sheetName,
                gridProperties: {
                  frozenRowCount: 1,
                  rowCount: requiredRows,
                  columnCount: requiredCols,
                },
              },
            },
          },
        ],
      }),
    });
    targetSheetId = addRes.replies?.[0]?.addSheet?.properties?.sheetId;
  } else if (existingTab.columnCount < requiredCols || existingTab.rowCount < requiredRows) {
    await sheetsFetch(
      `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheet.spreadsheetId)}:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        body: JSON.stringify({
          requests: [
            {
              updateSheetProperties: {
                properties: {
                  sheetId: existingTab.sheetId,
                  gridProperties: {
                    frozenRowCount: 1,
                    rowCount: Math.max(existingTab.rowCount, requiredRows),
                    columnCount: Math.max(existingTab.columnCount, requiredCols),
                  },
                },
                fields: 'gridProperties(frozenRowCount,rowCount,columnCount)',
              },
            },
          ],
        }),
      }
    );
  }

  // Clear previous Students grid so old mismatched columns never linger
  await sheetsFetch(
    `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheet.spreadsheetId)}/values/${encodeURIComponent(quoteSheetName(sheetName))}:clear`,
    accessToken,
    {
      method: 'POST',
      body: JSON.stringify({}),
    }
  );

  // Build exact Row 1 headers + all student rows matching Source 1 columns 1:1
  const allValues: string[][] = [
    headerLabels,
    ...students.map((s) => serializeStudentForColumns(s, columns)),
  ];

  const writeRange = encodeURIComponent(`${quoteSheetName(sheetName)}!A1`);
  await sheetsFetch(
    `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheet.spreadsheetId)}/values/${writeRange}?valueInputOption=USER_ENTERED`,
    accessToken,
    {
      method: 'PUT',
      body: JSON.stringify({ values: allValues }),
    }
  );

  // Style Row 1 headers across all mirrored columns
  if (targetSheetId !== undefined && headerLabels.length > 0) {
    await sheetsFetch(
      `${SHEETS_BASE_URL}/${encodeURIComponent(spreadsheet.spreadsheetId)}:batchUpdate`,
      accessToken,
      {
        method: 'POST',
        body: JSON.stringify({
          requests: [
            {
              repeatCell: {
                range: {
                  sheetId: targetSheetId,
                  startRowIndex: 0,
                  endRowIndex: 1,
                  startColumnIndex: 0,
                  endColumnIndex: headerLabels.length,
                },
                cell: {
                  userEnteredFormat: {
                    backgroundColor: { red: 0.118, green: 0.227, blue: 0.541 },
                    textFormat: {
                      foregroundColor: { red: 1, green: 1, blue: 1 },
                      bold: true,
                    },
                  },
                },
                fields: 'userEnteredFormat(backgroundColor,textFormat)',
              },
            },
          ],
        }),
      }
    );
  }

  return getSpreadsheetMetadata(accessToken, spreadsheet.spreadsheetId);
}

// =========================================================================
// Data Parsers & Serializers (strictly from live Google Sheet rows)
// =========================================================================

export function parseStudents(rows: string[][]): StudentRecord[] {
  if (rows.length <= 1) return [];
  const parsed: StudentRecord[] = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r || r.every((cell) => !cell || !cell.trim())) continue;
    const rawGender = (r[2] || '').trim();
    const gender: 'ប្រុស' | 'ស្រី' =
      rawGender === 'ស្រី' || rawGender.toLowerCase() === 'f' || rawGender.toLowerCase() === 'female'
        ? 'ស្រី'
        : 'ប្រុស';
    const rawStatus = (r[7] || '').trim() as StudentStatus;
    const status: StudentStatus =
      rawStatus === 'ផ្អាកការសិក្សា' || rawStatus === 'ផ្លាស់ចេញ'
        ? rawStatus
        : 'កំពុងសិក្សា';

    parsed.push({
      rowNumber: i + 1,
      studentId: (r[0] || '').trim(),
      fullName: (r[1] || '').trim(),
      gender,
      dob: (r[3] || '').trim(),
      gradeClass: (r[4] || '').trim(),
      guardianName: (r[5] || '').trim(),
      guardianPhone: (r[6] || '').trim(),
      status,
      note: (r[8] || '').trim(),
    });
  }
  return parsed;
}

export function serializeStudent(student: Omit<StudentRecord, 'rowNumber'>): string[] {
  return [
    student.studentId,
    student.fullName,
    student.gender,
    student.dob,
    student.gradeClass,
    student.guardianName,
    student.guardianPhone,
    student.status,
    student.note,
  ];
}

export function serializeStudentForColumns(
  student: Omit<StudentRecord, 'rowNumber'>,
  columns: Source1ColumnDef[]
): string[] {
  if (!columns || columns.length === 0) {
    return serializeStudent(student);
  }
  return columns.map((col) => {
    if (student.extraFields && col.label in student.extraFields) {
      return (student.extraFields[col.label] ?? '').trim();
    }
    const h = col.label.toLowerCase();
    if (h.includes('អត្តលេខ') || h === 'id' || h.includes('studentid')) return student.studentId;
    if (h.includes('គោត្តនាម') || h.includes('ឈ្មោះសិស្ស') || h.includes('fullname')) return student.fullName;
    if (h.includes('ភេទ') || h.includes('gender') || h.includes('sex')) return student.gender;
    if (h.includes('កំណើត') || h.includes('dob') || h.includes('birth')) return student.dob;
    if (h.includes('ថ្នាក់') || h.includes('class') || h.includes('grade')) return student.gradeClass;
    if (h.includes('អាណាព្យាបាល') || h.includes('guardian')) return student.guardianName;
    if (h.includes('ទូរស័ព្ទ') || h.includes('phone') || h.includes('tel')) return student.guardianPhone;
    if (h.includes('ស្ថានភាព') || h.includes('status')) return student.status;
    if (h.includes('ផ្សេង') || h.includes('សម្គាល់') || h.includes('note')) return student.note;
    return '';
  });
}

export function parseAttendance(rows: string[][]): AttendanceRecord[] {
  if (rows.length <= 1) return [];
  const parsed: AttendanceRecord[] = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r || r.every((cell) => !cell || !cell.trim())) continue;
    const rawStatus = (r[5] || '').trim() as AttendanceStatus;
    const status: AttendanceStatus =
      rawStatus === 'ច្បាប់' || rawStatus === 'ឥតច្បាប់' ? rawStatus : 'មករៀន';

    parsed.push({
      rowNumber: i + 1,
      date: (r[0] || '').trim(),
      studentId: (r[1] || '').trim(),
      studentName: (r[2] || '').trim(),
      gradeClass: (r[3] || '').trim(),
      gender: (r[4] || '').trim(),
      status,
      reason: (r[6] || '').trim(),
      recordedBy: (r[7] || '').trim(),
    });
  }
  return parsed;
}

export function serializeAttendance(rec: Omit<AttendanceRecord, 'rowNumber'>): string[] {
  return [
    rec.date,
    rec.studentId,
    rec.studentName,
    rec.gradeClass,
    rec.gender,
    rec.status,
    rec.reason,
    rec.recordedBy,
  ];
}

export function parseDailyReports(rows: string[][]): DailyReportRecord[] {
  if (rows.length <= 1) return [];
  const parsed: DailyReportRecord[] = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r || r.every((cell) => !cell || !cell.trim())) continue;
    parsed.push({
      rowNumber: i + 1,
      date: (r[0] || '').trim(),
      totalStudents: Number(r[1]) || 0,
      femaleStudents: Number(r[2]) || 0,
      presentCount: Number(r[3]) || 0,
      excusedCount: Number(r[4]) || 0,
      unexcusedCount: Number(r[5]) || 0,
      attendanceRate: Number(r[6]) || 0,
      classesReported: Number(r[7]) || 0,
      principalEntries: Number(r[8]) || 0,
      teacherEntries: Number(r[9]) || 0,
      highlights: (r[10] || '').trim(),
      generatedBy: (r[11] || '').trim(),
      timestamp: (r[12] || '').trim(),
    });
  }
  return parsed.sort((a, b) => b.date.localeCompare(a.date));
}

export function serializeDailyReport(report: Omit<DailyReportRecord, 'rowNumber'>): (string | number)[] {
  return [
    report.date,
    report.totalStudents,
    report.femaleStudents,
    report.presentCount,
    report.excusedCount,
    report.unexcusedCount,
    report.attendanceRate,
    report.classesReported,
    report.principalEntries,
    report.teacherEntries,
    report.highlights,
    report.generatedBy,
    report.timestamp,
  ];
}

export function parseBookRows(
  rows: string[][],
  book: GovernanceBookConfig
): BookEntryRow[] {
  if (rows.length <= 1) return [];
  const parsed: BookEntryRow[] = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r || r.every((cell) => !cell || !cell.trim())) continue;
    const values: Record<string, string> = {};
    book.columns.forEach((col, colIndex) => {
      values[col.key] = (r[colIndex] || '').trim();
    });
    parsed.push({
      rowNumber: i + 1,
      values,
    });
  }
  return parsed;
}

export function serializeBookRow(
  values: Record<string, string>,
  book: GovernanceBookConfig
): string[] {
  return book.columns.map((col) => (values[col.key] ?? '').trim());
}

// =========================================================================
// Non-sensitive Workbook Bookmarks (Spreadsheet IDs & Titles only)
// =========================================================================

export function loadWorkbookBookmarks(): SavedWorkbookBookmark[] {
  try {
    const raw = localStorage.getItem(BOOKMARKS_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw) as SavedWorkbookBookmark[];
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export function saveWorkbookBookmark(spreadsheetId: string, title: string): SavedWorkbookBookmark[] {
  const existing = loadWorkbookBookmarks().filter((b) => b.spreadsheetId !== spreadsheetId);
  const updated: SavedWorkbookBookmark[] = [
    { spreadsheetId, title, lastOpened: new Date().toISOString() },
    ...existing,
  ].slice(0, 6);
  try {
    localStorage.setItem(BOOKMARKS_KEY, JSON.stringify(updated));
    localStorage.setItem(ACTIVE_SHEET_KEY, spreadsheetId);
  } catch {
    // ignore
  }
  return updated;
}

export function getLastActiveSpreadsheetId(): string | null {
  try {
    return localStorage.getItem(ACTIVE_SHEET_KEY);
  } catch {
    return null;
  }
}

export function clearActiveSpreadsheetId(): void {
  try {
    localStorage.removeItem(ACTIVE_SHEET_KEY);
  } catch {
    // ignore
  }
}

export function downloadCsvWithBom(filename: string, headers: string[], rows: Array<Array<string | number>>) {
  const escapeCell = (value: string | number) => {
    const str = String(value ?? '');
    if (/[",\n\r]/.test(str)) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };
  const csvLines = [
    headers.map(escapeCell).join(','),
    ...rows.map((r) => r.map(escapeCell).join(',')),
  ];
  const blob = new Blob(['\uFEFF' + csvLines.join('\r\n')], {
    type: 'text/csv;charset=utf-8;',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}
