import ExcelJS from 'exceljs';
import type { ReportRow } from '../types/report';
import { SCORE_RANKS, type MonthlySubjectTable } from './monthlyScoreLogic';
import { buildExportFilename, formatDisplayDate, formatFileDate } from './reportLogic';

export interface ExcelExportInput {
  branchName: string;
  className: string;
  sessionDate: string;
  startTime: string;
  rows: ReportRow[];
}

export interface StaffCheckoutExportRow {
  stt: number;
  fullName: string;
  checkoutTime: string;
}

export interface StaffCheckoutsExportInput {
  branchName: string;
  workDate: string;
  sessionLabel?: string;
  rows: StaffCheckoutExportRow[];
}

const FONT_NAME = 'Times New Roman';

const THIN_BORDER: Partial<ExcelJS.Border> = {
  style: 'thin',
  color: { argb: 'FF1E293B' },
};

const FULL_THIN_BORDERS: Partial<ExcelJS.Borders> = {
  top: THIN_BORDER,
  left: THIN_BORDER,
  bottom: THIN_BORDER,
  right: THIN_BORDER,
};

function sanitizeSheetName(raw: string): string {
  const cleaned = raw.replace(/[\\/*?:[\]]/g, ' ').trim();
  return (cleaned || 'Bao cao').slice(0, 31);
}

export async function exportReportToExcel(input: ExcelExportInput): Promise<string> {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Trung tâm Việt Bắc';
  workbook.created = new Date();

  const sheetName = sanitizeSheetName(`KQH ${input.className}`);
  const worksheet = workbook.addWorksheet(sheetName, {
    views: [{ showGridLines: true }],
  });

  // Row 1 & Row 2: Merged title block across A..G, yellow background, bold red text, centered
  worksheet.mergeCells('A1:G1');
  worksheet.mergeCells('A2:G2');

  const titleCell = worksheet.getCell('A1');
  titleCell.value = `KẾT QUẢ HỌC LỚP ${input.className.toUpperCase()}`;
  titleCell.font = {
    name: FONT_NAME,
    size: 14,
    bold: true,
    color: { argb: 'FFDC2626' },
  };
  titleCell.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFEF08A' },
  };
  titleCell.alignment = {
    horizontal: 'center',
    vertical: 'middle',
  };

  const dateCell = worksheet.getCell('A2');
  dateCell.value = `NGÀY ${formatDisplayDate(input.sessionDate)}`;
  dateCell.font = {
    name: FONT_NAME,
    size: 12,
    bold: true,
    color: { argb: 'FFDC2626' },
  };
  dateCell.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFEF08A' },
  };
  dateCell.alignment = {
    horizontal: 'center',
    vertical: 'middle',
  };

  for (let col = 1; col <= 7; col++) {
    worksheet.getCell(1, col).border = {
      top: THIN_BORDER,
      left: col === 1 ? THIN_BORDER : undefined,
      right: col === 7 ? THIN_BORDER : undefined,
    };
    worksheet.getCell(2, col).border = {
      bottom: THIN_BORDER,
      left: col === 1 ? THIN_BORDER : undefined,
      right: col === 7 ? THIN_BORDER : undefined,
    };
  }

  worksheet.getRow(1).height = 26;
  worksheet.getRow(2).height = 22;

  // Row 3: Column headers with mint green background, bold text, centered, autofilter
  const headers = [
    'STT',
    'HỌ VÀ TÊN',
    'ĐIỂM KT',
    'NHẬN XÉT BÀI TẬP',
    'HỌC BÙ',
    'TĂNG CƯỜNG',
    'GHI CHÚ',
  ];

  const headerRow = worksheet.getRow(3);
  headerRow.values = headers;
  headerRow.height = 26;

  for (let col = 1; col <= 7; col++) {
    const cell = headerRow.getCell(col);
    cell.font = {
      name: FONT_NAME,
      size: 11,
      bold: true,
      color: { argb: 'FF0F172A' },
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFC8F7DC' },
    };
    cell.alignment = {
      horizontal: 'center',
      vertical: 'middle',
      wrapText: true,
    };
    cell.border = FULL_THIN_BORDERS;
  }

  // Enable Excel AutoFilter on the header row (A3:G3 or full table range)
  const lastRowNumber = Math.max(3, 3 + input.rows.length);
  worksheet.autoFilter = {
    from: { row: 3, column: 1 },
    to: { row: lastRowNumber, column: 7 },
  };

  // Data rows starting at row 4
  let maxNameLen = 22;
  let maxRemarkLen = 28;

  input.rows.forEach((row, index) => {
    const excelRow = worksheet.getRow(4 + index);
    const scoreValue: string | number =
      row.scoreDisplay === 'Nghỉ'
        ? 'Nghỉ'
        : row.rawScore !== null
          ? row.rawScore
          : '';

    excelRow.values = [
      row.stt,
      row.fullName,
      scoreValue,
      row.remark,
      row.makeupSchedule,
      row.reinforcementSchedule,
      row.note,
    ];

    maxNameLen = Math.max(maxNameLen, row.fullName.length + 4);
    maxRemarkLen = Math.max(maxRemarkLen, Math.min(48, (row.remark || '').length + 4));

    const sttCell = excelRow.getCell(1);
    sttCell.font = { name: FONT_NAME, size: 11 };
    sttCell.alignment = { horizontal: 'center', vertical: 'middle' };

    const nameCell = excelRow.getCell(2);
    nameCell.font = { name: FONT_NAME, size: 11, bold: true };
    nameCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };

    const scoreCell = excelRow.getCell(3);
    scoreCell.font = {
      name: FONT_NAME,
      size: 11,
      bold: row.scoreDisplay === 'Nghỉ',
      color: row.scoreDisplay === 'Nghỉ' ? { argb: 'FFDC2626' } : { argb: 'FF0F172A' },
    };
    scoreCell.alignment = { horizontal: 'center', vertical: 'middle' };

    const remarkCell = excelRow.getCell(4);
    remarkCell.font = { name: FONT_NAME, size: 11 };
    remarkCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };

    const makeupCell = excelRow.getCell(5);
    makeupCell.font = { name: FONT_NAME, size: 11, bold: true };
    makeupCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

    const reinforcementCell = excelRow.getCell(6);
    reinforcementCell.font = { name: FONT_NAME, size: 11, bold: true };
    reinforcementCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

    const noteCell = excelRow.getCell(7);
    noteCell.font = { name: FONT_NAME, size: 11 };
    noteCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };

    for (let col = 1; col <= 7; col++) {
      excelRow.getCell(col).border = FULL_THIN_BORDERS;
    }

    const estimatedLines = Math.max(
      1,
      Math.ceil((row.remark || '').length / 34),
      Math.ceil((row.makeupSchedule || '').length / 20),
      Math.ceil((row.reinforcementSchedule || '').length / 20),
    );
    excelRow.height = Math.max(22, estimatedLines * 16 + 6);
  });

  worksheet.columns = [
    { key: 'stt', width: 7 },
    { key: 'fullName', width: Math.min(36, maxNameLen) },
    { key: 'score', width: 13 },
    { key: 'remark', width: Math.min(48, maxRemarkLen) },
    { key: 'makeup', width: 22 },
    { key: 'reinforcement', width: 22 },
    { key: 'note', width: 20 },
  ];

  const filename = buildExportFilename(
    input.branchName,
    input.className,
    input.sessionDate,
    input.startTime,
  );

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

export async function exportStaffCheckoutsToExcel(
  input: StaffCheckoutsExportInput,
): Promise<string> {
  if (input.rows.length === 0) {
    throw new Error('Không có dữ liệu giờ về để xuất Excel.');
  }

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Trung tâm giáo dục Việt Bắc';
  workbook.created = new Date();

  const sessionTag = input.sessionLabel ? ` ${input.sessionLabel}` : '';
  const sheetName = sanitizeSheetName(`Gio ve${sessionTag} ${formatFileDate(input.workDate)}`);
  const worksheet = workbook.addWorksheet(sheetName, {
    views: [{ showGridLines: true }],
  });

  worksheet.mergeCells('A1:C1');
  worksheet.mergeCells('A2:C2');

  const branchTitle = input.branchName ? ` · ${input.branchName.toUpperCase()}` : '';
  const titleCell = worksheet.getCell('A1');
  titleCell.value = `BÁO CÁO GIỜ VỀ NHÂN SỰ${branchTitle}`;
  titleCell.font = {
    name: FONT_NAME,
    size: 13,
    bold: true,
    color: { argb: 'FFDC2626' },
  };
  titleCell.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFEF08A' },
  };
  titleCell.alignment = { horizontal: 'center', vertical: 'middle' };

  const sessionPrefix = input.sessionLabel
    ? `BUỔI ${input.sessionLabel.toUpperCase()} · `
    : '';
  const dateCell = worksheet.getCell('A2');
  dateCell.value = `${sessionPrefix}NGÀY ${formatDisplayDate(input.workDate)}`;
  dateCell.font = {
    name: FONT_NAME,
    size: 11,
    bold: true,
    color: { argb: 'FFDC2626' },
  };
  dateCell.fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFEF08A' },
  };
  dateCell.alignment = { horizontal: 'center', vertical: 'middle' };

  for (let col = 1; col <= 3; col++) {
    worksheet.getCell(1, col).border = {
      top: THIN_BORDER,
      left: col === 1 ? THIN_BORDER : undefined,
      right: col === 3 ? THIN_BORDER : undefined,
    };
    worksheet.getCell(2, col).border = {
      bottom: THIN_BORDER,
      left: col === 1 ? THIN_BORDER : undefined,
      right: col === 3 ? THIN_BORDER : undefined,
    };
  }

  worksheet.getRow(1).height = 26;
  worksheet.getRow(2).height = 22;

  const headerRow = worksheet.getRow(3);
  headerRow.values = ['STT', 'HỌ TÊN', 'GIỜ VỀ'];
  headerRow.height = 26;

  for (let col = 1; col <= 3; col++) {
    const cell = headerRow.getCell(col);
    cell.font = {
      name: FONT_NAME,
      size: 11,
      bold: true,
      color: { argb: 'FF0F172A' },
    };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFC8F7DC' },
    };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = FULL_THIN_BORDERS;
  }

  const lastRowNumber = Math.max(3, 3 + input.rows.length);
  worksheet.autoFilter = {
    from: { row: 3, column: 1 },
    to: { row: lastRowNumber, column: 3 },
  };

  let maxNameLen = 24;
  input.rows.forEach((row, index) => {
    const excelRow = worksheet.getRow(4 + index);
    excelRow.values = [row.stt, row.fullName, row.checkoutTime || ''];
    excelRow.height = 22;

    maxNameLen = Math.max(maxNameLen, row.fullName.length + 4);

    const sttCell = excelRow.getCell(1);
    sttCell.font = { name: FONT_NAME, size: 11 };
    sttCell.alignment = { horizontal: 'center', vertical: 'middle' };

    const nameCell = excelRow.getCell(2);
    nameCell.font = { name: FONT_NAME, size: 11, bold: true };
    nameCell.alignment = { horizontal: 'left', vertical: 'middle' };

    const timeCell = excelRow.getCell(3);
    timeCell.font = { name: FONT_NAME, size: 11 };
    timeCell.alignment = { horizontal: 'center', vertical: 'middle' };

    for (let col = 1; col <= 3; col++) {
      excelRow.getCell(col).border = FULL_THIN_BORDERS;
    }
  });

  worksheet.columns = [
    { key: 'stt', width: 8 },
    { key: 'fullName', width: Math.min(40, maxNameLen) },
    { key: 'checkoutTime', width: 16 },
  ];

  const safeBranch = sanitizeSegment(input.branchName) || 'Co_so';
  const safeSession = input.sessionLabel ? `_${sanitizeSegment(input.sessionLabel)}` : '';
  const filename = `Bao_gio_ve${safeSession}_${safeBranch}_${formatFileDate(input.workDate)}.xlsx`;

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

export interface MonthlyScoresExportInput {
  branchName: string;
  /** "Khối 9" or "Lớp 9A1" */
  scopeLabel: string;
  yearMonth: string;
  /** Each subject becomes its own worksheet */
  tables: MonthlySubjectTable[];
}

export async function exportMonthlyScoresToExcel(input: MonthlyScoresExportInput): Promise<string> {
  if (input.tables.length === 0) {
    throw new Error('Không có dữ liệu điểm tháng để xuất Excel.');
  }

  const [year, month] = input.yearMonth.split('-');
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'Trung tâm giáo dục Việt Bắc';
  workbook.created = new Date();
  const headers = ['STT', 'HỌ VÀ TÊN', 'LỚP', 'ĐIỂM TB', 'XẾP LOẠI', 'GHI CHÚ'];
  const lastCol = headers.length;

  for (const table of input.tables) {
    const worksheet = workbook.addWorksheet(sanitizeSheetName(table.name), {
      views: [{ state: 'frozen', ySplit: 3, showGridLines: true }],
    });

    const titles = [
      `TỔNG HỢP ĐIỂM MÔN ${table.name.toUpperCase()} THÁNG ${month}/${year}`,
      [input.branchName, input.scopeLabel].filter(Boolean).join(' · ').toUpperCase(),
    ];
    titles.forEach((text, i) => {
      worksheet.mergeCells(i + 1, 1, i + 1, lastCol);
      const cell = worksheet.getCell(i + 1, 1);
      cell.value = text;
      cell.font = {
        name: FONT_NAME,
        size: i === 0 ? 14 : 12,
        bold: true,
        color: { argb: 'FFDC2626' },
      };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF08A' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      worksheet.getRow(i + 1).height = i === 0 ? 26 : 22;
    });

    const headerRow = worksheet.getRow(3);
    headerRow.values = headers;
    headerRow.height = 26;
    for (let col = 1; col <= lastCol; col++) {
      const cell = headerRow.getCell(col);
      cell.font = { name: FONT_NAME, size: 11, bold: true, color: { argb: 'FF0F172A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC8F7DC' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.border = FULL_THIN_BORDERS;
    }

    table.rows.forEach((row, index) => {
      const excelRow = worksheet.getRow(4 + index);
      excelRow.values = [
        index + 1,
        row.fullName,
        row.classNames.join(', '),
        row.average,
        row.rank === null ? 'Chưa có điểm' : SCORE_RANKS[row.rank].label,
        row.note,
      ];
      for (let col = 1; col <= lastCol; col++) {
        const cell = excelRow.getCell(col);
        const isText = col === 2 || col === 3 || col === lastCol;
        cell.font = { name: FONT_NAME, size: 11, bold: col === 2 };
        cell.alignment = {
          horizontal: isText ? 'left' : 'center',
          vertical: 'middle',
          wrapText: col === lastCol,
        };
        cell.border = FULL_THIN_BORDERS;
      }
      excelRow.getCell(4).numFmt = '0.0';
      if (row.rank !== row.baseRank) {
        excelRow.getCell(5).fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFEF3C7' },
        };
      }
      excelRow.height = Math.max(22, Math.ceil(row.note.length / 65) * 16 + 6);
    });

    worksheet.autoFilter = {
      from: { row: 3, column: 1 },
      to: { row: 3 + table.rows.length, column: lastCol },
    };
    const nameWidth = Math.max(24, ...table.rows.map((r) => r.fullName.length + 4));
    [7, Math.min(36, nameWidth), 18, 12, 16, 70].forEach((width, i) => {
      worksheet.getColumn(i + 1).width = width;
    });
  }

  const safeBranch = sanitizeSegment(input.branchName) || 'Co_so';
  const filename = `Tong_hop_diem_${safeBranch}_${sanitizeSegment(input.scopeLabel)}_${month}-${year}.xlsx`;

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
