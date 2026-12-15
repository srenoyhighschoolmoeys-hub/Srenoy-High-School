import {
  Source3JoinedEntry,
  detect4DigitIdColumnIndex,
  normalize4DigitStudentId,
} from './studentPlanGenerator';

export interface ParsedSource3Column {
  index: number;
  colLetter: string;
  label: string;
}

export interface ParsedSource3Tab {
  tabTitle: string;
  columns: ParsedSource3Column[];
  dataRows: Array<{ sheetRowNum: number; cells: string[] }>;
  idColIdx: number;
}

function indexToColLetters(index: number): string {
  let n = index + 1;
  let result = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

function scoreHeaderRowCandidate(row: string[]): number {
  let score = 0;
  let nonEmpty = 0;
  row.forEach((cell) => {
    const t = (cell || '').trim().toLowerCase();
    if (!t) return;
    nonEmpty += 1;
    if (t.includes('អត្តលេខ') || t.includes('student id') || t.includes('student_id')) score += 12;
    if (
      t.includes('ស្គាល់តួអក្សរ') ||
      t.includes('ស្គាល់សូរ') ||
      t.includes('វាក្យស័ព្ទ') ||
      t.includes('អានស្ទាត់') ||
      t.includes('អានយល់ន័យ')
    ) {
      score += 10;
    }
    if (t.includes('ភាសាខ្មែរ') || t.includes('ខ្មែរ') || t.includes('គណិត')) score += 8;
    if (t.includes('កម្រិតថ្នាក់') || t.includes('កម្រិតពិន្ទុ') || t.includes('កម្រិត')) score += 7;
    if (
      t.includes('ឈ្មោះ') ||
      t.includes('នាមត្រកូល') ||
      t.includes('នាមខ្លួន') ||
      t.includes('គោត្តនាម') ||
      t.includes('ថ្នាក់') ||
      t.includes('ភេទ')
    ) {
      score += 5;
    }
    if (/^[a-f]$/.test(t)) score += 4;
    if (t.includes('ពិន្ទុ') || t.includes('និទ្ទេស') || t.includes('លទ្ធផល')) score += 4;
  });
  // Prefer rows with multiple header columns rather than a single centered title cell
  if (nonEmpty <= 2 && score < 12) return 0;
  return score;
}

function isSubHeaderRow(row: string[]): boolean {
  let subHeaderHits = 0;
  let dataLikeHits = 0;
  row.forEach((cell) => {
    const t = (cell || '').trim();
    if (!t) return;
    const low = t.toLowerCase();
    if (
      /^[a-f]$/.test(low) ||
      low === 'ផែន' ||
      low === 'សម្រេច' ||
      low.includes('ស្គាល់តួអក្សរ') ||
      low.includes('ស្គាល់សូរ') ||
      low.includes('វាក្យស័ព្ទ') ||
      low.includes('អានស្ទាត់') ||
      low.includes('អានយល់ន័យ') ||
      low.includes('កម្រិតពិន្ទុ') ||
      low.includes('និទ្ទេស') ||
      low.includes('ពិន្ទុ') ||
      low.includes('កម្រិត') ||
      low.includes('លទ្ធផល') ||
      low.includes('ដើមឆ្នាំ') ||
      low.includes('ត្រីមាស') ||
      low.includes('ចុងឆ្នាំ') ||
      low.includes('អត្តលេខ')
    ) {
      subHeaderHits += 1;
    } else if (/^\d{4,6}$/.test(t) || /^\d+(?:\.\d+)?$/.test(t)) {
      dataLikeHits += 1;
    }
  });
  return subHeaderHits >= 2 && dataLikeHits === 0;
}

function isGroupBannerHeaderRow(row: string[]): boolean {
  let groupHits = 0;
  let nonEmpty = 0;
  row.forEach((cell) => {
    const t = (cell || '').trim().toLowerCase();
    if (!t) return;
    nonEmpty += 1;
    if (
      t.includes('ភាសាខ្មែរ') ||
      t.includes('ខ្មែរ') ||
      t.includes('គណិត') ||
      t.includes('ស្គាល់តួអក្សរ') ||
      t.includes('ស្គាល់សូរ') ||
      t.includes('វាក្យស័ព្ទ') ||
      t.includes('អានស្ទាត់') ||
      t.includes('អានយល់ន័យ') ||
      t.includes('ថ្នាក់ទី') ||
      t.includes('កម្រិត') ||
      t.includes('ដើមឆ្នាំ') ||
      t.includes('ត្រីមាស') ||
      t.includes('ចុងឆ្នាំ') ||
      t.includes('លទ្ធផល')
    ) {
      groupHits += 1;
    }
  });
  // Group banner rows usually have 1–12 non-empty merged cells spanning multiple sub-columns
  return groupHits >= 1 && nonEmpty <= 12;
}

/**
 * Smartly parses ANY Source 3 sheet tab — automatically detecting 1-, 2-, or 3-row merged headers
 * (e.g. merged "មុខវិជ្ជាភាសាខ្មែរ" / "មុខវិជ្ជាគណិតវិទ្យា" banners over sub-columns "ស្គាល់តួអក្សរ".."A"-"F")
 * and locating the Student ID column (អត្តលេខ).
 */
export function parseSource3TabSmart(rawRows: string[][], tabTitle: string): ParsedSource3Tab {
  if (!rawRows || rawRows.length === 0) {
    return { tabTitle, columns: [], dataRows: [], idColIdx: -1 };
  }

  const maxCols = rawRows.reduce((max, r) => Math.max(max, r.length), 1);

  // 1. Locate the strongest header row within the first 8 rows
  const scanLimit = Math.min(8, rawRows.length);
  let headerRowIdx = 0;
  let bestScore = -1;
  for (let r = 0; r < scanLimit; r++) {
    const sc = scoreHeaderRowCandidate(rawRows[r] || []);
    if (sc > bestScore) {
      bestScore = sc;
      headerRowIdx = r;
    }
  }

  // 2. Include optional merged group banner row directly above AND sub-header row directly below
  let startHeaderRow = headerRowIdx;
  let endHeaderRow = headerRowIdx;

  if (
    startHeaderRow > 0 &&
    isGroupBannerHeaderRow(rawRows[startHeaderRow - 1] || []) &&
    scoreHeaderRowCandidate(rawRows[startHeaderRow - 1] || []) > 0
  ) {
    startHeaderRow -= 1;
  }
  while (
    endHeaderRow + 1 < rawRows.length &&
    endHeaderRow - startHeaderRow < 2 &&
    isSubHeaderRow(rawRows[endHeaderRow + 1] || [])
  ) {
    endHeaderRow += 1;
  }

  // Forward-fill merged parent header rows (every header row except the bottom-most sub-header row)
  const headerLayers: string[][] = [];
  for (let r = startHeaderRow; r <= endHeaderRow; r++) {
    const src = rawRows[r] || [];
    const filled: string[] = [];
    const shouldForwardFill = r < endHeaderRow;
    let carry = '';
    for (let c = 0; c < maxCols; c++) {
      const val = (src[c] || '').trim();
      if (val) {
        carry = val;
        filled.push(val);
      } else if (shouldForwardFill && carry) {
        // Stop carrying across leading ID/Name columns when next row has an ID/Name header
        const bottomLabel = (rawRows[endHeaderRow]?.[c] || '').trim().toLowerCase();
        if (
          bottomLabel.includes('អត្តលេខ') ||
          bottomLabel.includes('ឈ្មោះ') ||
          bottomLabel.includes('នាម') ||
          bottomLabel.includes('ភេទ') ||
          bottomLabel.includes('ថ្នាក់')
        ) {
          filled.push('');
        } else {
          filled.push(carry);
        }
      } else {
        filled.push('');
      }
    }
    headerLayers.push(filled);
  }

  // Build deduplicated combined column labels
  const usedLabels = new Map<string, number>();
  const columns: ParsedSource3Column[] = Array.from({ length: maxCols }, (_, colIdx) => {
    const colLetter = indexToColLetters(colIdx);
    const parts: string[] = [];
    headerLayers.forEach((layer) => {
      const v = (layer[colIdx] || '').trim();
      if (v && !parts.some((p) => p.toLowerCase() === v.toLowerCase())) {
        parts.push(v);
      }
    });
    const baseLabel = parts.length > 0 ? parts.join(' | ') : `ជួរឈរ ${colLetter}`;
    const seenCount = usedLabels.get(baseLabel) || 0;
    usedLabels.set(baseLabel, seenCount + 1);
    const label = seenCount === 0 ? baseLabel : `${baseLabel} (${colLetter})`;
    return { index: colIdx, colLetter, label };
  });

  const dataRows = rawRows
    .slice(endHeaderRow + 1)
    .map((cells, i) => ({
      sheetRowNum: endHeaderRow + 2 + i,
      cells,
    }))
    .filter((r) => r.cells.some((c) => (c || '').trim() !== ''));

  // Prioritize explicit អត្តលេខ header first, then statistical 4–6 digit ID detector
  const explicitIdIdx = columns.findIndex((c) => {
    const low = c.label.toLowerCase();
    return low.includes('អត្តលេខ') || low.includes('student id') || low.includes('student_id');
  });
  const idColIdx =
    explicitIdIdx >= 0 ? explicitIdIdx : detect4DigitIdColumnIndex(columns, dataRows);

  return { tabTitle, columns, dataRows, idColIdx };
}

/**
 * Merges ALL parsed Source 3 tabs (e.g. separate Khmer & Math tabs, or multi-class tabs)
 * into a unified lookup Map keyed by normalized Student ID (and raw ID).
 */
export function mergeSource3TabsIntoLookup(
  parsedTabs: ParsedSource3Tab[]
): Map<string, Source3JoinedEntry> {
  const byId = new Map<string, Source3JoinedEntry>();

  parsedTabs.forEach((tab) => {
    if (tab.idColIdx < 0 || tab.dataRows.length === 0) return;

    tab.dataRows.forEach((row) => {
      const rawId = (row.cells[tab.idColIdx] || '').trim();
      const idNorm = normalize4DigitStudentId(rawId);
      if (!idNorm && !rawId) return;

      const rowCells: Record<string, string> = {
        __tabTitle: tab.tabTitle,
      };
      const summaryParts: string[] = [];

      tab.columns.forEach((col) => {
        const val = (row.cells[col.index] || '').trim();
        rowCells[col.label] = val;
        rowCells[`__col:${col.colLetter}`] = val;
        rowCells[`__hdr:${col.colLetter}`] = col.label;
        if (val && col.index !== tab.idColIdx && summaryParts.length < 4) {
          summaryParts.push(`${col.label}: ${val}`);
        }
      });

      const summary = summaryParts.join(' · ');

      const mergeAtKey = (mapKey: string) => {
        const existing = byId.get(mapKey);
        if (!existing) {
          byId.set(mapKey, {
            cells: { ...rowCells },
            allRows: [{ ...rowCells }],
            summary,
            rowNum: row.sheetRowNum,
          });
        } else {
          Object.entries(rowCells).forEach(([k, v]) => {
            if (k === '__tabTitle' || k.startsWith('__col:') || k.startsWith('__hdr:')) return;
            if (v && !existing.cells[k]) {
              existing.cells[k] = v;
            }
          });
          existing.allRows.push({ ...rowCells });
          if (summary && !existing.summary.includes(summary)) {
            existing.summary = existing.summary ? `${existing.summary} | ${summary}` : summary;
          }
        }
      };

      if (idNorm) mergeAtKey(idNorm);
      if (rawId && rawId.toLowerCase() !== idNorm) {
        mergeAtKey(`raw:${rawId.toLowerCase()}`);
      }
    });
  });

  return byId;
}
