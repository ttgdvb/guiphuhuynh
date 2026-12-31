import ExcelJS from 'exceljs';
import type {
  AccountingBranchConfig,
  AccountingLedgerRow,
  AccountingSubjectLabels,
} from '../types/accounting';
import {
  buildImportedStudentKey,
  computeRowAutoTotal,
  createBlankLedgerRow,
  formatAccountingListHeading,
  formatJoinDateDisplay,
  formatMonthHeading,
  formatPhoneClean,
  recalculateRowAmounts,
} from './accountingLogic';

const FONT_NAME = 'Times New Roman';

const THIN_BORDER: Partial<ExcelJS.Border> = {
  style: 'thin',
  color: { argb: 'FF0F172A' },
};

const FULL_BORDERS: Partial<ExcelJS.Borders> = {
  top: THIN_BORDER,
  left: THIN_BORDER,
  bottom: THIN_BORDER,
  right: THIN_BORDER,
};

const OLD_DEBT_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFECECE2' },
};

const HIGHLIGHT_YELLOW_FILL: ExcelJS.Fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FFFFFF00' },
};

function sanitizeSegment(raw: string): string {
  return raw
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .replace(/[^a-zA-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

function sanitizeSheetName(raw: string): string {
  const cleaned = raw.replace(/[\\/*?:[\]]/g, ' ').replace(/\s+/g, ' ').trim();
  return (cleaned || 'Ke_toan').slice(0, 31);
}

export interface AccountingExportInput {
  branchName: string;
  gradeLevel: string;
  yearMonth: string;
  rows: AccountingLedgerRow[];
  highlightMissingPhone: boolean;
  subjectLabels?: AccountingSubjectLabels;
  classFilterLabel?: string;
  /** Classes studied in parallel, per `studentKey` (e.g. "3A1 + 3Đ1 (đuổi)") */
  parallelClassesByStudent?: Record<string, string>;
  /** Class each student is listed under, per `studentKey` */
  classNameByStudent?: Record<string, string>;
  /** Optional suffix displayed on E1 (e.g. "TÍNH THEO BUỔI ĐÃ HỌC ĐẾN 15/04/2026") */
  headingSuffix?: string;
  /** Optional filename prefix (defaults to "Ke_toan") */
  filenamePrefix?: string;
}

/**
 * Exports the monthly accounting sheet based on the user's PDF template:
 * 5-row header, 2-row-per-student (Bố / Mẹ), plus class and join-date columns.
 */
export async function exportAccountingToExcel(input: AccountingExportInput): Promise<string> {
  if (input.rows.length === 0) {
    throw new Error('Chưa có học sinh nào trong sổ kế toán để xuất Excel.');
  }

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Trung tâm giáo dục Việt Bắc';
  workbook.created = new Date();

  const monthHeading = formatMonthHeading(input.yearMonth);
  const sheetTitle = sanitizeSheetName(
    input.classFilterLabel
      ? `${input.classFilterLabel} ${input.yearMonth}`
      : `Lop ${input.gradeLevel} ${input.yearMonth}`,
  );
  const ws = workbook.addWorksheet(sheetTitle, {
    views: [{ showGridLines: true, state: 'frozen', xSplit: 3, ySplit: 5 }],
    pageSetup: {
      orientation: 'landscape',
      paperSize: 9, // A4
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      printTitlesRow: '1:5',
      margins: {
        left: 0.25,
        right: 0.25,
        top: 0.35,
        bottom: 0.35,
        header: 0.15,
        footer: 0.15,
      },
    },
  });

  // Merge exact 5-row header structure (Lớp at col C, Ngày nhập học at col F).
  // Col X (parallel classes) comes last so the file can still be imported by column position.
  const LAST_COL = 24;
  ws.mergeCells('A1:F2');
  ws.mergeCells('G1:X1');
  ws.mergeCells('G2:R2');
  ws.mergeCells('S2:X2');

  ws.mergeCells('A3:A5');
  ws.mergeCells('B3:B5');
  ws.mergeCells('C3:C5');
  ws.mergeCells('D3:E5');
  ws.mergeCells('F3:F5');

  ws.mergeCells('G3:I3');
  ws.mergeCells('J3:L3');
  ws.mergeCells('M3:O3');
  ws.mergeCells('P3:R3');

  ws.mergeCells('S3:S5');
  ws.mergeCells('T3:T5');
  ws.mergeCells('U3:U5');
  ws.mergeCells('V3:V5');
  ws.mergeCells('W3:W5');
  ws.mergeCells('X3:X5');

  ws.mergeCells('G4:H4');
  ws.mergeCells('I4:I5');
  ws.mergeCells('J4:K4');
  ws.mergeCells('L4:L5');
  ws.mergeCells('M4:N4');
  ws.mergeCells('O4:O5');
  ws.mergeCells('P4:Q4');
  ws.mergeCells('R4:R5');

  ws.getCell('A1').value = formatAccountingListHeading(input.gradeLevel, input.classFilterLabel);
  ws.getCell('G1').value = input.headingSuffix
    ? `${monthHeading} — ${input.headingSuffix}`
    : monthHeading;
  ws.getCell('G2').value = 'Môn';
  ws.getCell('S2').value = 'Đơn vị tính: Nghìn đồng';

  ws.getCell('A3').value = 'STT';
  ws.getCell('B3').value = 'HỌ TÊN';
  ws.getCell('C3').value = 'LỚP';
  ws.getCell('D3').value = 'SĐT';
  ws.getCell('F3').value = 'Ngày nhập học';

  const labels: AccountingSubjectLabels = {
    math: input.subjectLabels?.math?.trim() || 'Toán',
    chemistry: input.subjectLabels?.chemistry?.trim() || 'Hoá học',
    physics: input.subjectLabels?.physics?.trim() || 'Vật Lý',
    english: input.subjectLabels?.english?.trim() || 'Tiếng Anh',
  };

  ws.getCell('G3').value = labels.math;
  ws.getCell('J3').value = labels.chemistry;
  ws.getCell('M3').value = labels.physics;
  ws.getCell('P3').value = labels.english;

  ws.getCell('S3').value = 'Số tiền';
  ws.getCell('T3').value = 'Ngày thu';
  ws.getCell('U3').value = 'Người thu';
  ws.getCell('V3').value = 'Người nộp';
  ws.getCell('W3').value = 'Ghi chú';
  ws.getCell('X3').value = 'Lớp học song song';

  ws.getCell('G4').value = monthHeading;
  ws.getCell('I4').value = 'Nợ cũ';
  ws.getCell('J4').value = monthHeading;
  ws.getCell('L4').value = 'Nợ cũ';
  ws.getCell('M4').value = monthHeading;
  ws.getCell('O4').value = 'Nợ cũ';
  ws.getCell('P4').value = monthHeading;
  ws.getCell('R4').value = 'Nợ cũ';

  const sessionAmountPairs: Array<[string, string]> = [
    ['G5', 'H5'],
    ['J5', 'K5'],
    ['M5', 'N5'],
    ['P5', 'Q5'],
  ];
  for (const [sCell, aCell] of sessionAmountPairs) {
    ws.getCell(sCell).value = 'Số buổi';
    ws.getCell(aCell).value = 'Số tiền';
  }

  // Style all header cells
  const oldDebtHeaderCols = new Set([9, 12, 15, 18]);
  for (let r = 1; r <= 5; r++) {
    for (let c = 1; c <= LAST_COL; c++) {
      const cell = ws.getCell(r, c);
      cell.font = {
        name: FONT_NAME,
        size: r === 4 || r === 5 ? 9 : 11,
        bold: true,
        color: { argb: 'FF0F172A' },
      };
      cell.alignment = {
        horizontal: 'center',
        vertical: 'middle',
        wrapText: true,
      };
      cell.border = FULL_BORDERS;
      if ((r === 4 || r === 5) && oldDebtHeaderCols.has(c)) {
        cell.fill = OLD_DEBT_FILL;
      }
    }
  }

  ws.getRow(1).height = 24;
  ws.getRow(2).height = 22;
  ws.getRow(3).height = 22;
  ws.getRow(4).height = 20;
  ws.getRow(5).height = 24;

  // Data rows: 2 Excel rows per student starting at row 6
  const numFmt = '#,##0;-#,##0;""';
  const sessionFmt = '#,##0.#;-#,##0.#;""';

  input.rows.forEach((row, index) => {
    const r1 = 6 + index * 2;
    const r2 = r1 + 1;

    // Merge vertical cells for every column except the Bố / Mẹ phone pair (D, E)
    const verticalMergeCols = [
      'A', 'B', 'C',
      'F',
      'G', 'H', 'I',
      'J', 'K', 'L',
      'M', 'N', 'O',
      'P', 'Q', 'R',
      'S', 'T', 'U', 'V', 'W', 'X',
    ];
    for (const colLetter of verticalMergeCols) {
      ws.mergeCells(`${colLetter}${r1}:${colLetter}${r2}`);
    }

    ws.getCell(`A${r1}`).value = index + 1;
    ws.getCell(`B${r1}`).value = row.fullName;
    ws.getCell(`C${r1}`).value = input.classNameByStudent?.[row.studentKey] || '';
    ws.getCell(`D${r1}`).value = 'Bố';
    ws.getCell(`E${r1}`).value = row.fatherPhone || '';
    ws.getCell(`D${r2}`).value = 'Mẹ';
    ws.getCell(`E${r2}`).value = row.motherPhone || '';
    ws.getCell(`F${r1}`).value = formatJoinDateDisplay(row.joinDate);

    ws.getCell(`G${r1}`).value = row.mathSessions || null;
    ws.getCell(`H${r1}`).value = row.mathAmount || null;
    ws.getCell(`I${r1}`).value = row.mathOldDebt || null;

    ws.getCell(`J${r1}`).value = row.chemistrySessions || null;
    ws.getCell(`K${r1}`).value = row.chemistryAmount || null;
    ws.getCell(`L${r1}`).value = row.chemistryOldDebt || null;

    ws.getCell(`M${r1}`).value = row.physicsSessions || null;
    ws.getCell(`N${r1}`).value = row.physicsAmount || null;
    ws.getCell(`O${r1}`).value = row.physicsOldDebt || null;

    ws.getCell(`P${r1}`).value = row.englishSessions || null;
    ws.getCell(`Q${r1}`).value = row.englishAmount || null;
    ws.getCell(`R${r1}`).value = row.englishOldDebt || null;

    const autoTotal = computeRowAutoTotal(row);
    if (row.paidAmount >= 0) {
      ws.getCell(`S${r1}`).value = row.paidAmount;
    } else {
      ws.getCell(`S${r1}`).value = {
        formula: `SUM(H${r1},I${r1},K${r1},L${r1},N${r1},O${r1},Q${r1},R${r1})`,
        result: autoTotal,
      };
    }

    ws.getCell(`T${r1}`).value = row.paidDate || '';
    ws.getCell(`U${r1}`).value = row.collector || '';
    ws.getCell(`V${r1}`).value = row.payer || '';
    ws.getCell(`W${r1}`).value = row.note || '';
    ws.getCell(`X${r1}`).value = input.parallelClassesByStudent?.[row.studentKey] || '';

    // Apply formatting and borders on both r1 and r2
    for (let r = r1; r <= r2; r++) {
      ws.getRow(r).height = 20;
      for (let c = 1; c <= LAST_COL; c++) {
        const cell = ws.getCell(r, c);
        cell.font = {
          name: FONT_NAME,
          size: 10,
          bold: c === 19,
          color: { argb: 'FF0F172A' },
        };
        cell.border = FULL_BORDERS;
        cell.alignment = {
          horizontal: c === 2 ? 'left' : c === 5 ? 'left' : 'center',
          vertical: 'middle',
          wrapText: c === 2 || c === 3 || c >= 21,
        };

        if (oldDebtHeaderCols.has(c)) {
          cell.fill = OLD_DEBT_FILL;
        }
      }
    }

    // Number formats
    for (const col of ['G', 'J', 'M', 'P']) {
      ws.getCell(`${col}${r1}`).numFmt = sessionFmt;
    }
    for (const col of ['H', 'I', 'K', 'L', 'N', 'O', 'Q', 'R', 'S']) {
      ws.getCell(`${col}${r1}`).numFmt = numFmt;
    }

    // Yellow highlights matching PDF conventions
    if (row.highlightName) {
      ws.getCell(`B${r1}`).fill = HIGHLIGHT_YELLOW_FILL;
      ws.getCell(`B${r2}`).fill = HIGHLIGHT_YELLOW_FILL;
    }
    const yellowFather =
      row.highlightFatherPhone ||
      (input.highlightMissingPhone && !row.fatherPhone.trim() && !row.motherPhone.trim());
    const yellowMother =
      row.highlightMotherPhone ||
      (input.highlightMissingPhone && !row.motherPhone.trim() && !row.fatherPhone.trim());

    if (yellowFather) {
      ws.getCell(`E${r1}`).fill = HIGHLIGHT_YELLOW_FILL;
    }
    if (yellowMother) {
      ws.getCell(`E${r2}`).fill = HIGHLIGHT_YELLOW_FILL;
    }
  });

  // Summary total row at bottom
  const totalRowNum = 6 + input.rows.length * 2;
  ws.mergeCells(`A${totalRowNum}:F${totalRowNum}`);
  ws.getCell(`A${totalRowNum}`).value = `TỔNG CỘNG (${input.rows.length} học sinh)`;

  const lastDataRow = totalRowNum - 1;
  const sumCols = ['G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S'];
  for (const col of sumCols) {
    ws.getCell(`${col}${totalRowNum}`).value = {
      formula: `SUM(${col}6:${col}${lastDataRow})`,
    };
    ws.getCell(`${col}${totalRowNum}`).numFmt = ['G', 'J', 'M', 'P'].includes(col)
      ? sessionFmt
      : numFmt;
  }

  ws.getRow(totalRowNum).height = 24;
  for (let c = 1; c <= LAST_COL; c++) {
    const cell = ws.getCell(totalRowNum, c);
    cell.font = {
      name: FONT_NAME,
      size: 10,
      bold: true,
      color: { argb: 'FF0F172A' },
    };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = FULL_BORDERS;
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFF1F5F9' },
    };
  }

  // Exact column widths matching PDF proportions + Ngày nhập học
  ws.columns = [
    { width: 5.5 }, // A: STT
    { width: 24 }, // B: HỌ TÊN
    { width: 11 }, // C: Lớp
    { width: 5 }, // D: Bố / Mẹ
    { width: 14 }, // E: SĐT
    { width: 12 }, // F: Ngày nhập học
    { width: 7.5 }, // G: Toán buổi
    { width: 9 }, // H: Toán tiền
    { width: 8.5 }, // I: Toán nợ cũ
    { width: 7.5 }, // J: Hóa buổi
    { width: 9 }, // K: Hóa tiền
    { width: 8.5 }, // L: Hóa nợ cũ
    { width: 7.5 }, // M: Lý buổi
    { width: 9 }, // N: Lý tiền
    { width: 8.5 }, // O: Lý nợ cũ
    { width: 7.5 }, // P: Anh buổi
    { width: 9 }, // Q: Anh tiền
    { width: 8.5 }, // R: Anh nợ cũ
    { width: 10.5 }, // S: Số tiền
    { width: 12 }, // T: Ngày thu
    { width: 14 }, // U: Người thu
    { width: 14 }, // V: Người nộp
    { width: 11 }, // W: Ghi chú
    { width: 20 }, // X: Lớp học song song
  ];

  const safeBranch = sanitizeSegment(input.branchName) || 'Co_so';
  const safeGrade = sanitizeSegment(input.gradeLevel) || 'Lop';
  const safeClass = input.classFilterLabel ? sanitizeSegment(input.classFilterLabel) : '';
  const prefix = input.filenamePrefix ? sanitizeSegment(input.filenamePrefix) : 'Ke_toan';
  const filename = safeClass
    ? `${prefix}_${safeClass}_${safeBranch}_${input.yearMonth}.xlsx`
    : `${prefix}_Lop_${safeGrade}_${safeBranch}_${input.yearMonth}.xlsx`;

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1000);

  return filename;
}

function cellToString(cell: ExcelJS.Cell): string {
  const val = cell.value;
  if (val === null || val === undefined) return '';
  if (typeof val === 'string') return val.trim();
  if (typeof val === 'number') return String(val);
  if (val instanceof Date) {
    const dd = String(val.getDate()).padStart(2, '0');
    const mm = String(val.getMonth() + 1).padStart(2, '0');
    const yyyy = val.getFullYear();
    return `${dd}/${mm}/${yyyy}`;
  }
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined && val.result !== null) {
      return String(val.result).trim();
    }
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText
        .map((part) => (typeof part.text === 'string' ? part.text : ''))
        .join('')
        .trim();
    }
    if ('text' in val && typeof val.text === 'string') {
      return val.text.trim();
    }
  }
  return '';
}

function cellToNumber(cell: ExcelJS.Cell): number {
  const raw = cellToString(cell).replace(/[.,\s](?=\d{3}\b)/g, '').replace(',', '.');
  if (!raw) return 0;
  const parsed = Number(raw);
  return Number.isFinite(parsed) ? parsed : 0;
}

function normalizeHeader(raw: string): string {
  return raw
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

export interface AccountingExcelImportResult {
  rows: AccountingLedgerRow[];
  subjectLabels?: Partial<AccountingSubjectLabels>;
}

/**
 * Imports students, parent phone numbers, subject sessions/debts, and notes from an uploaded .xlsx file.
 * Supports BOTH:
 * 1) The 2-row-per-student Việt Bắc accounting template (columns A..U with Bố/Mẹ rows)
 * 2) Flat 1-row-per-student Excel lists (columns like Họ tên, SĐT Bố, SĐT Mẹ, Ghi chú, ...)
 */
export async function importAccountingFromExcel(
  file: File,
  config: AccountingBranchConfig,
): Promise<AccountingExcelImportResult> {
  const buffer = await file.arrayBuffer();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(buffer);

  const ws = workbook.worksheets[0];
  if (!ws || ws.rowCount < 2) {
    throw new Error('File Excel trống hoặc không có dữ liệu hợp lệ.');
  }

  // Detect whether this is the 2-row-per-student accounting template: "Bố"/"Mẹ" sit in column C,
  // or in column D when the file has the class column
  let boMeRowCount = 0;
  let templateStartRow = -1;
  let classShift = 0;
  for (let r = 1; r <= Math.min(ws.rowCount, 30); r++) {
    const labelCol = [3, 4].find((c) =>
      ['bo', 'me'].includes(normalizeHeader(cellToString(ws.getCell(r, c)))),
    );
    if (labelCol) {
      boMeRowCount += 1;
      if (templateStartRow === -1) {
        templateStartRow = r;
        classShift = labelCol - 3;
      }
    }
  }

  const importedRows: AccountingLedgerRow[] = [];

  if (boMeRowCount >= 2 && templateStartRow > 0) {
    // Detect whether column 5 (E) is "Ngày nhập học" (22-col format) or subject 1 (legacy 21-col format)
    const subjectLabels: Partial<AccountingSubjectLabels> = {};
    const headerRow = Math.max(1, templateStartRow - 3);
    const col5HeaderNorm = normalizeHeader(cellToString(ws.getCell(headerRow, 5 + classShift)));
    const hasJoinDateCol =
      col5HeaderNorm.includes('nhap hoc') ||
      col5HeaderNorm.includes('ngay vao') ||
      col5HeaderNorm.includes('bat dau');
    const colShift = classShift + (hasJoinDateCol ? 1 : 0);

    const s1Label = cellToString(ws.getCell(headerRow, 5 + colShift));
    const s2Label = cellToString(ws.getCell(headerRow, 8 + colShift));
    const s3Label = cellToString(ws.getCell(headerRow, 11 + colShift));
    const s4Label = cellToString(ws.getCell(headerRow, 14 + colShift));
    if (s1Label && !normalizeHeader(s1Label).includes('thang') && !normalizeHeader(s1Label).includes('so buoi')) {
      subjectLabels.math = s1Label.slice(0, 64);
    }
    if (s2Label && !normalizeHeader(s2Label).includes('thang') && !normalizeHeader(s2Label).includes('so buoi')) {
      subjectLabels.chemistry = s2Label.slice(0, 64);
    }
    if (s3Label && !normalizeHeader(s3Label).includes('thang') && !normalizeHeader(s3Label).includes('so buoi')) {
      subjectLabels.physics = s3Label.slice(0, 64);
    }
    if (s4Label && !normalizeHeader(s4Label).includes('thang') && !normalizeHeader(s4Label).includes('so buoi')) {
      subjectLabels.english = s4Label.slice(0, 64);
    }

    // Parse 2-row-per-student accounting template
    for (let r = templateStartRow; r <= ws.rowCount; r += 2) {
      const nameRaw = cellToString(ws.getCell(r, 2));
      const label1 = normalizeHeader(cellToString(ws.getCell(r, 3 + classShift)));
      const label2 = r + 1 <= ws.rowCount ? normalizeHeader(cellToString(ws.getCell(r + 1, 3 + classShift))) : '';
      const isTotalRow = normalizeHeader(cellToString(ws.getCell(r, 1))).startsWith('tong');
      if (isTotalRow) break;
      // A merged title row between students takes one row, not a Bố / Mẹ pair
      if (nameRaw && nameRaw === cellToString(ws.getCell(r, 1)) && label1 !== 'bo' && label1 !== 'me') {
        r -= 1;
        continue;
      }
      if (!nameRaw && label1 !== 'bo') continue;
      if (!nameRaw) continue;

      const phone1 = formatPhoneClean(cellToString(ws.getCell(r, 4 + classShift)));
      const phone2 =
        r + 1 <= ws.rowCount ? formatPhoneClean(cellToString(ws.getCell(r + 1, 4 + classShift))) : '';

      const fatherPhone = label1 === 'me' ? phone2 : phone1;
      const motherPhone = label2 === 'bo' ? phone1 : phone2;

      const row = createBlankLedgerRow(
        buildImportedStudentKey(nameRaw, importedRows.length + 1),
        importedRows.length + 1,
        nameRaw,
        'import',
      );

      row.fatherPhone = fatherPhone;
      row.motherPhone = motherPhone;
      if (hasJoinDateCol) {
        row.joinDate = formatJoinDateDisplay(cellToString(ws.getCell(r, 5 + classShift)));
      }
      row.mathSessions = Math.max(0, cellToNumber(ws.getCell(r, 5 + colShift)));
      row.mathAmount = Math.max(0, cellToNumber(ws.getCell(r, 6 + colShift)));
      row.mathOldDebt = cellToNumber(ws.getCell(r, 7 + colShift));
      row.chemistrySessions = Math.max(0, cellToNumber(ws.getCell(r, 8 + colShift)));
      row.chemistryAmount = Math.max(0, cellToNumber(ws.getCell(r, 9 + colShift)));
      row.chemistryOldDebt = cellToNumber(ws.getCell(r, 10 + colShift));
      row.physicsSessions = Math.max(0, cellToNumber(ws.getCell(r, 11 + colShift)));
      row.physicsAmount = Math.max(0, cellToNumber(ws.getCell(r, 12 + colShift)));
      row.physicsOldDebt = cellToNumber(ws.getCell(r, 13 + colShift));
      row.englishSessions = Math.max(0, cellToNumber(ws.getCell(r, 14 + colShift)));
      row.englishAmount = Math.max(0, cellToNumber(ws.getCell(r, 15 + colShift)));
      row.englishOldDebt = cellToNumber(ws.getCell(r, 16 + colShift));
      row.paidDate = cellToString(ws.getCell(r, 18 + colShift)).slice(0, 32);
      row.collector = cellToString(ws.getCell(r, 19 + colShift)).slice(0, 150);
      row.payer = cellToString(ws.getCell(r, 20 + colShift)).slice(0, 150);
      row.note = cellToString(ws.getCell(r, 21 + colShift)).slice(0, 200);

      // If sessions exist but amount is blank, auto-calc from branch config
      const hasAnyAmount =
        row.mathAmount > 0 ||
        row.chemistryAmount > 0 ||
        row.physicsAmount > 0 ||
        row.englishAmount > 0;
      const hasAnySessions =
        row.mathSessions > 0 ||
        row.chemistrySessions > 0 ||
        row.physicsSessions > 0 ||
        row.englishSessions > 0;

      importedRows.push(!hasAnyAmount && hasAnySessions ? recalculateRowAmounts(row, config) : row);
    }

    return {
      rows: importedRows,
      subjectLabels: Object.keys(subjectLabels).length > 0 ? subjectLabels : undefined,
    };
  }

  // Fallback: Parse flat 1-row-per-student Excel sheet by matching column headers
  let headerRowIndex = 1;
  let colName = -1;
  let colFatherPhone = -1;
  let colMotherPhone = -1;
  let colGenericPhone = -1;
  let colJoinDate = -1;
  let colNote = -1;
  let colOldDebt = -1;

  for (let r = 1; r <= Math.min(ws.rowCount, 10); r++) {
    let foundName = -1;
    ws.getRow(r).eachCell((cell, colNum) => {
      const h = normalizeHeader(cellToString(cell));
      if (!h) return;
      if (h.includes('ho ten') || h.includes('ho va ten') || h === 'ten hoc sinh' || h === 'ten') {
        foundName = colNum;
      }
    });
    if (foundName !== -1) {
      headerRowIndex = r;
      colName = foundName;
      ws.getRow(r).eachCell((cell, colNum) => {
        const h = normalizeHeader(cellToString(cell));
        if (!h) return;
        if ((h.includes('sdt') || h.includes('dien thoai') || h.includes('phone')) && h.includes('bo')) {
          colFatherPhone = colNum;
        } else if (
          (h.includes('sdt') || h.includes('dien thoai') || h.includes('phone')) &&
          h.includes('me')
        ) {
          colMotherPhone = colNum;
        } else if (h === 'bo') {
          colFatherPhone = colNum;
        } else if (h === 'me') {
          colMotherPhone = colNum;
        } else if (
          colGenericPhone === -1 &&
          (h.includes('sdt') || h.includes('dien thoai') || h.includes('phone'))
        ) {
          colGenericPhone = colNum;
        } else if (
          h.includes('nhap hoc') ||
          h.includes('ngay vao') ||
          h.includes('ngay bat dau') ||
          h.includes('join date')
        ) {
          colJoinDate = colNum;
        } else if (h.includes('ghi chu') || h.includes('note') || h.includes('mien')) {
          colNote = colNum;
        } else if (h.includes('no cu')) {
          colOldDebt = colNum;
        }
      });
      break;
    }
  }

  if (colName === -1) {
    throw new Error(
      'Không tìm thấy cột "HỌ TÊN" hoặc "Họ và tên" trong file Excel. Hãy kiểm tra lại dòng tiêu đề.',
    );
  }

  for (let r = headerRowIndex + 1; r <= ws.rowCount; r++) {
    const fullName = cellToString(ws.getCell(r, colName));
    if (!fullName) continue;
    const norm = normalizeHeader(fullName);
    if (norm.startsWith('tong cong') || norm === 'tong') continue;

    const row = createBlankLedgerRow(
      buildImportedStudentKey(fullName, importedRows.length + 1),
      importedRows.length + 1,
      fullName,
      'import',
    );
    if (colFatherPhone !== -1) {
      row.fatherPhone = formatPhoneClean(cellToString(ws.getCell(r, colFatherPhone)));
    } else if (colGenericPhone !== -1) {
      row.fatherPhone = formatPhoneClean(cellToString(ws.getCell(r, colGenericPhone)));
    }
    if (colMotherPhone !== -1) {
      row.motherPhone = formatPhoneClean(cellToString(ws.getCell(r, colMotherPhone)));
    }
    if (colJoinDate !== -1) {
      row.joinDate = formatJoinDateDisplay(cellToString(ws.getCell(r, colJoinDate)));
    }
    if (colNote !== -1) {
      row.note = cellToString(ws.getCell(r, colNote)).slice(0, 200);
    }
    if (colOldDebt !== -1) {
      row.mathOldDebt = cellToNumber(ws.getCell(r, colOldDebt));
    }

    importedRows.push(row);
  }

  if (importedRows.length === 0) {
    throw new Error('Không đọc được dòng học sinh nào từ file Excel đã chọn.');
  }

  return { rows: importedRows };
}

export interface AttendedSessionsExportRow {
  fullName: string;
  fatherPhone: string;
  motherPhone: string;
  joinDate?: string;
  mathAttended: number;
  mathAmount: number;
  mathScheduled: number;
  chemistryAttended: number;
  chemistryAmount: number;
  chemistryScheduled: number;
  physicsAttended: number;
  physicsAmount: number;
  physicsScheduled: number;
  englishAttended: number;
  englishAmount: number;
  englishScheduled: number;
  totalAttended: number;
  totalAttendedAmount: number;
  totalOldDebt: number;
  grandTotal: number;
  totalExcused: number;
  totalUnreachable: number;
  totalSupplementary: number;
  note: string;
  detailNote: string;
  className: string;
  parallelClasses: string;
}

export async function exportAttendedSessionsToExcel(input: {
  branchName: string;
  gradeLevel: string;
  yearMonth: string;
  cutoffDateDisplay: string;
  classFilterLabel?: string;
  subjectLabels: AccountingSubjectLabels;
  unitPrices: {
    math: number;
    chemistry: number;
    physics: number;
    english: number;
  };
  includeMakeup: boolean;
  includeSupplementary: boolean;
  includeOldDebt: boolean;
  rows: AttendedSessionsExportRow[];
}): Promise<string> {
  if (input.rows.length === 0) {
    throw new Error('Chưa có dữ liệu điểm danh học sinh để xuất Excel.');
  }

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Trung tâm giáo dục Việt Bắc';
  workbook.created = new Date();

  const sheetTitle = sanitizeSheetName(
    input.classFilterLabel
      ? `Tinh_tien ${input.classFilterLabel}`
      : `Tinh_tien Khoi ${input.gradeLevel}`,
  );
  const ws = workbook.addWorksheet(sheetTitle, {
    views: [{ showGridLines: true, state: 'frozen', xSplit: 3, ySplit: 5 }],
    pageSetup: {
      orientation: 'landscape',
      paperSize: 9,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      printTitlesRow: '1:5',
    },
  });

  const lastColLetter = input.includeOldDebt ? 'W' : 'U';
  const totalCols = input.includeOldDebt ? 23 : 21;

  ws.mergeCells(`A1:${lastColLetter}1`);
  ws.getCell('A1').value = `${formatAccountingListHeading(input.gradeLevel, input.classFilterLabel)} — TÍNH HỌC PHÍ THEO SỐ BUỔI ĐÃ HỌC ĐẾN ${input.cutoffDateDisplay}`;
  ws.getCell('A1').font = { name: FONT_NAME, size: 13, bold: true, color: { argb: 'FF0F172A' } };
  ws.getCell('A1').alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getRow(1).height = 26;

  const modes = ['Đi học chính (Đ)'];
  if (input.includeMakeup) modes.push('Học bù (B)');
  if (input.includeSupplementary) modes.push('Tăng cường (TC)');
  if (input.includeOldDebt) modes.push('Cộng nợ cũ');

  ws.mergeCells(`A2:${lastColLetter}2`);
  ws.getCell('A2').value = `${formatMonthHeading(input.yearMonth)} · Cơ sở: ${input.branchName || '—'} · Quy tắc: ${modes.join(' + ')} · Đơn vị tính: Nghìn đồng`;
  ws.getCell('A2').font = { name: FONT_NAME, size: 10, italic: true, color: { argb: 'FF475569' } };
  ws.getCell('A2').alignment = { horizontal: 'center', vertical: 'middle' };
  ws.getRow(2).height = 20;

  ws.getRow(3).height = 6;

  // Row 4 & 5: Grouped headers (col C = Lớp, col E = Ngày nhập học)
  ws.mergeCells('A4:A5');
  ws.mergeCells('B4:B5');
  ws.mergeCells('C4:C5');
  ws.mergeCells('D4:D5');
  ws.mergeCells('E4:E5');
  ws.mergeCells('F4:G4');
  ws.mergeCells('H4:I4');
  ws.mergeCells('J4:K4');
  ws.mergeCells('L4:M4');
  ws.mergeCells('N4:N5');
  ws.mergeCells('O4:O5');

  ws.getCell('A4').value = 'STT';
  ws.getCell('B4').value = 'Họ tên học sinh';
  ws.getCell('C4').value = 'Lớp';
  ws.getCell('D4').value = 'SĐT Bố / Mẹ';
  ws.getCell('E4').value = 'Ngày nhập học';
  ws.getCell('F4').value = `${input.subjectLabels.math} (${input.unitPrices.math}k/b)`;
  ws.getCell('H4').value = `${input.subjectLabels.chemistry} (${input.unitPrices.chemistry}k/b)`;
  ws.getCell('J4').value = `${input.subjectLabels.physics} (${input.unitPrices.physics}k/b)`;
  ws.getCell('L4').value = `${input.subjectLabels.english} (${input.unitPrices.english}k/b)`;
  ws.getCell('N4').value = 'Tổng buổi';
  ws.getCell('O4').value = 'Tiền đã học';

  const pairCols = ['F', 'G', 'H', 'I', 'J', 'K', 'L', 'M'];
  for (let i = 0; i < pairCols.length; i += 2) {
    ws.getCell(`${pairCols[i]}5`).value = 'Buổi';
    ws.getCell(`${pairCols[i + 1]}5`).value = 'Số tiền';
  }

  let colOffset = 16; // P = 16
  if (input.includeOldDebt) {
    ws.mergeCells('P4:P5');
    ws.mergeCells('Q4:Q5');
    ws.getCell('P4').value = 'Nợ cũ';
    ws.getCell('Q4').value = 'Tổng phải thu';
    colOffset = 18; // R = 18
  }

  const tailHeaders = ['Nghỉ P', 'Nghỉ K', 'Tăng cường', 'Ghi chú / %', 'Chi tiết điểm danh', 'Lớp học song song'];
  tailHeaders.forEach((label, idx) => {
    const colNum = colOffset + idx;
    ws.mergeCells(4, colNum, 5, colNum);
    ws.getCell(4, colNum).value = label;
  });

  ws.getRow(4).height = 22;
  ws.getRow(5).height = 20;
  for (let r = 4; r <= 5; r++) {
    for (let c = 1; c <= totalCols; c++) {
      const cell = ws.getCell(r, c);
      cell.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cell.border = FULL_BORDERS;
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: {
          argb:
            c === 15 || (input.includeOldDebt && c === 17)
              ? 'FFCCFBF1'
              : input.includeOldDebt && c === 16
                ? 'FFECECE2'
                : 'FFE2E8F0',
        },
      };
    }
  }

  const numFmt = '#,##0;-#,##0;""';
  const sessionFmt = '#,##0.#;-#,##0.#;""';

  input.rows.forEach((row, idx) => {
    const rowNum = 6 + idx;
    const r = ws.getRow(rowNum);
    r.height = 22;
    const phoneDisplay = [
      row.fatherPhone ? `B: ${row.fatherPhone}` : '',
      row.motherPhone ? `M: ${row.motherPhone}` : '',
    ]
      .filter(Boolean)
      .join(' / ');

    const baseValues: Array<string | number | null | ExcelJS.CellFormulaValue> = [
      idx + 1,
      row.fullName,
      row.className,
      phoneDisplay,
      formatJoinDateDisplay(row.joinDate),
      row.mathAttended || null,
      row.mathAmount || null,
      row.chemistryAttended || null,
      row.chemistryAmount || null,
      row.physicsAttended || null,
      row.physicsAmount || null,
      row.englishAttended || null,
      row.englishAmount || null,
      {
        formula: `SUM(F${rowNum},H${rowNum},J${rowNum},L${rowNum})`,
        result: row.totalAttended,
      },
      {
        formula: `SUM(G${rowNum},I${rowNum},K${rowNum},M${rowNum})`,
        result: row.totalAttendedAmount,
      },
    ];

    if (input.includeOldDebt) {
      baseValues.push(
        row.totalOldDebt || null,
        {
          formula: `O${rowNum}+P${rowNum}`,
          result: row.grandTotal,
        },
      );
    }

    baseValues.push(
      row.totalExcused || null,
      row.totalUnreachable || null,
      row.totalSupplementary || null,
      row.note || '',
      row.detailNote || '',
      row.parallelClasses || '',
    );

    baseValues.forEach((val, cIdx) => {
      const colNum = cIdx + 1;
      const cell = r.getCell(colNum);
      cell.value = val;
      const isMoneyCol =
        colNum === 7 ||
        colNum === 9 ||
        colNum === 11 ||
        colNum === 13 ||
        colNum === 15 ||
        (input.includeOldDebt && (colNum === 16 || colNum === 17));
      const isSessionCol =
        colNum === 6 || colNum === 8 || colNum === 10 || colNum === 12 || colNum === 14;

      if (isMoneyCol) cell.numFmt = numFmt;
      if (isSessionCol) cell.numFmt = sessionFmt;

      cell.font = {
        name: FONT_NAME,
        size: 10,
        bold: colNum === 15 || (input.includeOldDebt && colNum === 17),
        color: { argb: 'FF0F172A' },
      };
      cell.alignment = {
        horizontal:
          colNum === 2 || colNum === 4 || colNum >= totalCols - 1 ? 'left' : 'center',
        vertical: 'middle',
        wrapText: (colNum >= 2 && colNum <= 4) || colNum >= totalCols - 1,
      };
      cell.border = FULL_BORDERS;
      if (input.includeOldDebt && colNum === 16) {
        cell.fill = OLD_DEBT_FILL;
      }
    });
  });

  const totalRowNum = 6 + input.rows.length;
  const lastRowNum = totalRowNum - 1;
  const totalRow = ws.getRow(totalRowNum);
  totalRow.height = 24;
  ws.mergeCells(`A${totalRowNum}:E${totalRowNum}`);
  totalRow.getCell(1).value = `TỔNG CỘNG (${input.rows.length} học sinh)`;

  const sumColIndices = input.includeOldDebt
    ? [6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20]
    : [6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18];

  for (const colNum of sumColIndices) {
    const colLetter = ws.getColumn(colNum).letter;
    const cell = totalRow.getCell(colNum);
    cell.value = { formula: `SUM(${colLetter}6:${colLetter}${lastRowNum})` };
    const isMoneyCol =
      colNum === 7 ||
      colNum === 9 ||
      colNum === 11 ||
      colNum === 13 ||
      colNum === 15 ||
      (input.includeOldDebt && (colNum === 16 || colNum === 17));
    cell.numFmt = isMoneyCol ? numFmt : sessionFmt;
  }

  for (let c = 1; c <= totalCols; c++) {
    const cell = totalRow.getCell(c);
    cell.font = { name: FONT_NAME, size: 10, bold: true, color: { argb: 'FF0F172A' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = FULL_BORDERS;
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
  }

  ws.columns = input.includeOldDebt
    ? [
        { width: 5.5 }, // A: STT
        { width: 24 }, // B: Họ tên
        { width: 11 }, // C: Lớp
        { width: 22 }, // D: SĐT
        { width: 13 }, // E: Ngày nhập học
        { width: 7.5 }, // F: Toán buổi
        { width: 10 }, // G: Toán tiền
        { width: 7.5 }, // H: Hóa buổi
        { width: 10 }, // I: Hóa tiền
        { width: 7.5 }, // J: Lý buổi
        { width: 10 }, // K: Lý tiền
        { width: 7.5 }, // L: Anh buổi
        { width: 10 }, // M: Anh tiền
        { width: 9.5 }, // N: Tổng buổi
        { width: 12 }, // O: Tiền đã học
        { width: 10 }, // P: Nợ cũ
        { width: 13 }, // Q: Tổng phải thu
        { width: 8 }, // R: Nghỉ P
        { width: 8 }, // S: Nghỉ K
        { width: 10 }, // T: Tăng cường
        { width: 12 }, // U: Ghi chú
        { width: 28 }, // V: Chi tiết điểm danh
        { width: 20 }, // W: Lớp học song song
      ]
    : [
        { width: 5.5 }, // A: STT
        { width: 24 }, // B: Họ tên
        { width: 11 }, // C: Lớp
        { width: 22 }, // D: SĐT
        { width: 13 }, // E: Ngày nhập học
        { width: 7.5 }, // F: Toán buổi
        { width: 10 }, // G: Toán tiền
        { width: 7.5 }, // H: Hóa buổi
        { width: 10 }, // I: Hóa tiền
        { width: 7.5 }, // J: Lý buổi
        { width: 10 }, // K: Lý tiền
        { width: 7.5 }, // L: Anh buổi
        { width: 10 }, // M: Anh tiền
        { width: 9.5 }, // N: Tổng buổi
        { width: 12 }, // O: Tiền đã học
        { width: 8 }, // P: Nghỉ P
        { width: 8 }, // Q: Nghỉ K
        { width: 10 }, // R: Tăng cường
        { width: 12 }, // S: Ghi chú
        { width: 28 }, // T: Chi tiết điểm danh
        { width: 20 }, // U: Lớp học song song
      ];

  const safeBranch = sanitizeSegment(input.branchName) || 'Co_so';
  const safeScope = input.classFilterLabel
    ? sanitizeSegment(input.classFilterLabel)
    : `Khoi_${sanitizeSegment(input.gradeLevel) || 'Lop'}`;
  const filename = `Tinh_tien_Buoi_da_hoc_${safeScope}_${safeBranch}_${input.yearMonth}.xlsx`;

  const buffer = await workbook.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1000);

  return filename;
}
