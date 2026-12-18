import type { ExcelExportInput } from './excelExport';
import type { GeneratedCheckoutImage } from './checkoutImageExport';
import { buildExportFilename, formatDisplayDate } from './reportLogic';
import type { ReportRow } from '../types/report';

export const DEFAULT_REPORT_IMAGE_PAGE_SIZE = 10;

function chunkRows<T>(rows: T[], size: number): T[][] {
  const chunks: T[][] = [];
  for (let i = 0; i < rows.length; i += size) {
    chunks.push(rows.slice(i, i + size));
  }
  return chunks;
}

function wrapTextLines(
  ctx: CanvasRenderingContext2D,
  rawText: string,
  maxWidth: number,
): string[] {
  const text = (rawText || '').replace(/\r\n/g, '\n').trim();
  if (!text) return [''];

  const paragraphs = text.split('\n');
  const lines: string[] = [];

  for (const para of paragraphs) {
    const trimmed = para.trim();
    if (!trimmed) {
      lines.push('');
      continue;
    }

    const words = trimmed.split(/\s+/);
    let currentLine = '';

    for (const word of words) {
      const candidate = currentLine ? `${currentLine} ${word}` : word;
      if (ctx.measureText(candidate).width <= maxWidth) {
        currentLine = candidate;
      } else if (!currentLine) {
        // Single long word: break by characters
        let chunk = '';
        for (const ch of word) {
          if (ctx.measureText(chunk + ch).width <= maxWidth) {
            chunk += ch;
          } else {
            if (chunk) lines.push(chunk);
            chunk = ch;
          }
        }
        currentLine = chunk;
      } else {
        lines.push(currentLine);
        currentLine = word;
      }
    }

    if (currentLine) {
      lines.push(currentLine);
    }
  }

  return lines.length > 0 ? lines : [''];
}

function fitTextToWidth(
  ctx: CanvasRenderingContext2D,
  text: string,
  maxWidth: number,
): string {
  if (ctx.measureText(text).width <= maxWidth) {
    return text;
  }
  const ellipsis = '…';
  let truncated = text;
  while (truncated.length > 0 && ctx.measureText(`${truncated}${ellipsis}`).width > maxWidth) {
    truncated = truncated.slice(0, -1);
  }
  return truncated ? `${truncated}${ellipsis}` : text;
}

function canvasToBlob(canvas: HTMLCanvasElement): Promise<Blob> {
  return new Promise((resolve, reject) => {
    canvas.toBlob(
      (blob) => {
        if (!blob) {
          reject(new Error('Không thể tạo file ảnh PNG.'));
          return;
        }
        resolve(blob);
      },
      'image/png',
      1.0,
    );
  });
}

interface MeasuredRowLayout {
  row: ReportRow;
  nameLines: string[];
  remarkLines: string[];
  makeupLines: string[];
  reinforcementLines: string[];
  noteLines: string[];
  height: number;
}

async function renderReportPageToImage(params: {
  branchName: string;
  className: string;
  sessionDate: string;
  startTime: string;
  rows: ReportRow[];
  pageIndex: number;
  totalPages: number;
  totalStudents: number;
  colWidths: number[];
}): Promise<GeneratedCheckoutImage> {
  const {
    branchName,
    className,
    sessionDate,
    startTime,
    rows,
    pageIndex,
    totalPages,
    totalStudents,
    colWidths,
  } = params;

  const scale = 2;
  const paddingX = 24;
  const paddingTop = 24;
  const paddingBottom = 20;

  const tableWidth = colWidths.reduce((sum, w) => sum + w, 0);
  const titleRow1Height = 42;
  const titleRow2Height = 32;
  const headerHeight = 40;
  const footerHeight = 30;
  const lineHeight = 20;
  const cellPadY = 10;
  const cellPadX = 10;
  const minRowHeight = 36;

  const fontSerif = '"Times New Roman", Times, Georgia, serif';
  const fontSans = 'system-ui, -apple-system, "Segoe UI", Roboto, sans-serif';

  // Measure wrapped text per row using an offscreen context
  const measureCanvas = document.createElement('canvas');
  const measureCtx = measureCanvas.getContext('2d');
  if (!measureCtx) {
    throw new Error('Trình duyệt không hỗ trợ tạo ảnh Canvas.');
  }

  const measuredRows: MeasuredRowLayout[] = rows.map((row) => {
    measureCtx.font = `bold 14px ${fontSerif}`;
    const nameLines = wrapTextLines(measureCtx, row.fullName, colWidths[1] - cellPadX * 2);

    measureCtx.font = `14px ${fontSerif}`;
    const remarkLines = wrapTextLines(measureCtx, row.remark, colWidths[3] - cellPadX * 2);
    const noteLines = wrapTextLines(measureCtx, row.note, colWidths[6] - cellPadX * 2);

    measureCtx.font = `bold 13.5px ${fontSerif}`;
    const makeupLines = wrapTextLines(
      measureCtx,
      row.makeupSchedule,
      colWidths[4] - cellPadX * 2,
    );
    const reinforcementLines = wrapTextLines(
      measureCtx,
      row.reinforcementSchedule,
      colWidths[5] - cellPadX * 2,
    );

    const maxLines = Math.max(
      1,
      nameLines.length,
      remarkLines.length,
      makeupLines.length,
      reinforcementLines.length,
      noteLines.length,
    );
    const height = Math.max(minRowHeight, maxLines * lineHeight + cellPadY * 2);

    return {
      row,
      nameLines,
      remarkLines,
      makeupLines,
      reinforcementLines,
      noteLines,
      height,
    };
  });

  const rowsTotalHeight = measuredRows.reduce((sum, r) => sum + r.height, 0);
  const canvasWidth = tableWidth + paddingX * 2;
  const canvasHeight =
    paddingTop +
    titleRow1Height +
    titleRow2Height +
    headerHeight +
    rowsTotalHeight +
    footerHeight +
    paddingBottom;

  const canvas = document.createElement('canvas');
  canvas.width = canvasWidth * scale;
  canvas.height = canvasHeight * scale;

  const ctx = canvas.getContext('2d');
  if (!ctx) {
    throw new Error('Trình duyệt không hỗ trợ tạo ảnh Canvas.');
  }

  ctx.scale(scale, scale);

  // Outer sheet background
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvasWidth, canvasHeight);

  const x0 = paddingX;
  let y = paddingTop;

  // Compute column X offsets
  const colXs: number[] = [x0];
  for (const w of colWidths) {
    colXs.push(colXs[colXs.length - 1] + w);
  }

  // Row 1 & Row 2: Yellow banner
  ctx.fillStyle = '#FEF08A';
  ctx.fillRect(x0, y, tableWidth, titleRow1Height + titleRow2Height);

  ctx.strokeStyle = '#1E293B';
  ctx.lineWidth = 1;
  ctx.strokeRect(x0 + 0.5, y + 0.5, tableWidth - 1, titleRow1Height + titleRow2Height - 1);

  ctx.fillStyle = '#DC2626';
  ctx.font = `bold 17px ${fontSerif}`;
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillText(
    fitTextToWidth(ctx, `KẾT QUẢ HỌC LỚP ${className.toUpperCase()}`, tableWidth - 28),
    x0 + tableWidth / 2,
    y + titleRow1Height / 2 + 2,
  );

  y += titleRow1Height;

  const pageSuffix = totalPages > 1 ? ` · TRANG ${pageIndex + 1}/${totalPages}` : '';
  ctx.font = `bold 14px ${fontSerif}`;
  ctx.fillText(
    `NGÀY ${formatDisplayDate(sessionDate)}${pageSuffix}`,
    x0 + tableWidth / 2,
    y + titleRow2Height / 2 - 1,
  );

  y += titleRow2Height;

  // Row 3: Mint green column headers
  const headers = [
    'STT',
    'HỌ VÀ TÊN',
    'ĐIỂM KT',
    'NHẬN XÉT BÀI TẬP',
    'HỌC BÙ',
    'TĂNG CƯỜNG',
    'GHI CHÚ',
  ];

  ctx.fillStyle = '#C8F7DC';
  ctx.fillRect(x0, y, tableWidth, headerHeight);

  ctx.strokeStyle = '#1E293B';
  ctx.lineWidth = 1;
  ctx.strokeRect(x0 + 0.5, y + 0.5, tableWidth - 1, headerHeight - 1);

  for (let c = 1; c < colXs.length - 1; c++) {
    ctx.beginPath();
    ctx.moveTo(colXs[c] + 0.5, y);
    ctx.lineTo(colXs[c] + 0.5, y + headerHeight);
    ctx.stroke();
  }

  ctx.fillStyle = '#0F172A';
  ctx.font = `bold 13px ${fontSerif}`;
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  headers.forEach((label, idx) => {
    const midX = (colXs[idx] + colXs[idx + 1]) / 2;
    ctx.fillText(label, midX, y + headerHeight / 2);
  });

  y += headerHeight;

  // Helper to draw vertically centered multi-line left-aligned text
  const drawWrappedLeft = (
    lines: string[],
    colIndex: number,
    rowTop: number,
    rowH: number,
  ) => {
    const blockHeight = lines.length * lineHeight;
    const startY = rowTop + (rowH - blockHeight) / 2 + lineHeight / 2;
    ctx.textAlign = 'left';
    ctx.textBaseline = 'middle';
    lines.forEach((line, i) => {
      if (line) {
        ctx.fillText(line, colXs[colIndex] + cellPadX, startY + i * lineHeight);
      }
    });
  };

  // Helper to draw vertically centered multi-line centered text
  const drawWrappedCenter = (
    lines: string[],
    colIndex: number,
    rowTop: number,
    rowH: number,
  ) => {
    const blockHeight = lines.length * lineHeight;
    const startY = rowTop + (rowH - blockHeight) / 2 + lineHeight / 2;
    const midX = (colXs[colIndex] + colXs[colIndex + 1]) / 2;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    lines.forEach((line, i) => {
      if (line) {
        ctx.fillText(line, midX, startY + i * lineHeight);
      }
    });
  };

  // Data rows
  measuredRows.forEach((layout, index) => {
    const {
      row,
      nameLines,
      remarkLines,
      makeupLines,
      reinforcementLines,
      noteLines,
      height: rowH,
    } = layout;
    const rowY = y;

    ctx.fillStyle = index % 2 === 1 ? '#F8FAFC' : '#FFFFFF';
    ctx.fillRect(x0, rowY, tableWidth, rowH);

    ctx.strokeStyle = '#334155';
    ctx.lineWidth = 1;
    ctx.strokeRect(x0 + 0.5, rowY + 0.5, tableWidth - 1, rowH - 1);

    for (let c = 1; c < colXs.length - 1; c++) {
      ctx.beginPath();
      ctx.moveTo(colXs[c] + 0.5, rowY);
      ctx.lineTo(colXs[c] + 0.5, rowY + rowH);
      ctx.stroke();
    }

    const midY = rowY + rowH / 2;

    // 0: STT
    ctx.fillStyle = '#334155';
    ctx.font = `14px ${fontSerif}`;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(String(row.stt), (colXs[0] + colXs[1]) / 2, midY);

    // 1: HỌ VÀ TÊN
    ctx.fillStyle = '#0F172A';
    ctx.font = `bold 14px ${fontSerif}`;
    drawWrappedLeft(nameLines, 1, rowY, rowH);

    // 2: ĐIỂM KT
    const isAbsent = row.scoreDisplay === 'Nghỉ';
    ctx.fillStyle = isAbsent ? '#DC2626' : '#0F172A';
    ctx.font = isAbsent ? `bold 14px ${fontSerif}` : `14px ${fontSerif}`;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(row.scoreDisplay || '', (colXs[2] + colXs[3]) / 2, midY);

    // 3: NHẬN XÉT BÀI TẬP
    ctx.fillStyle = '#0F172A';
    ctx.font = `14px ${fontSerif}`;
    drawWrappedLeft(remarkLines, 3, rowY, rowH);

    // 4: HỌC BÙ
    ctx.fillStyle = '#0F172A';
    ctx.font = `bold 13.5px ${fontSerif}`;
    drawWrappedCenter(makeupLines, 4, rowY, rowH);

    // 5: TĂNG CƯỜNG
    ctx.fillStyle = '#0F172A';
    ctx.font = `bold 13.5px ${fontSerif}`;
    drawWrappedCenter(reinforcementLines, 5, rowY, rowH);

    // 6: GHI CHÚ
    ctx.fillStyle = '#0F172A';
    ctx.font = `14px ${fontSerif}`;
    drawWrappedLeft(noteLines, 6, rowY, rowH);

    y += rowH;
  });

  // Footer
  const startStt = rows[0]?.stt ?? 1;
  const endStt = rows[rows.length - 1]?.stt ?? startStt;
  const branchPrefix = branchName ? `${branchName} · ` : '';

  ctx.fillStyle = '#475569';
  ctx.font = `11px ${fontSans}`;
  ctx.textAlign = 'left';
  ctx.textBaseline = 'middle';
  ctx.fillText(
    `${branchPrefix}STT ${startStt}–${endStt} · Tổng ${totalStudents} học sinh`,
    x0,
    y + footerHeight / 2 + 4,
  );

  ctx.textAlign = 'right';
  ctx.fillText(
    `Ảnh ${pageIndex + 1}/${totalPages}`,
    x0 + tableWidth,
    y + footerHeight / 2 + 4,
  );

  const blob = await canvasToBlob(canvas);
  const dataUrl = canvas.toDataURL('image/png');

  const baseName = buildExportFilename(branchName, className, sessionDate, startTime).replace(
    /\.xlsx$/i,
    '',
  );
  const pagePart = totalPages > 1 ? `_Trang_${pageIndex + 1}-${totalPages}` : '';
  const filename = `${baseName}${pagePart}.png`;

  return {
    pageIndex,
    totalPages,
    startStt,
    endStt,
    rowCount: rows.length,
    filename,
    dataUrl,
    blob,
  };
}

export async function exportReportToImages(
  input: ExcelExportInput,
  pageSize = DEFAULT_REPORT_IMAGE_PAGE_SIZE,
): Promise<GeneratedCheckoutImage[]> {
  if (input.rows.length === 0) {
    throw new Error('Không có dữ liệu học sinh để xuất file ảnh.');
  }

  if (typeof document !== 'undefined' && document.fonts?.ready) {
    await document.fonts.ready;
  }

  // Measure consistent column widths across all pages so every split image aligns identically
  const measureCanvas = document.createElement('canvas');
  const measureCtx = measureCanvas.getContext('2d');
  let maxNameW = 190;
  let hasNote = false;
  if (measureCtx) {
    measureCtx.font = 'bold 14px "Times New Roman", Times, Georgia, serif';
    for (const row of input.rows) {
      maxNameW = Math.max(maxNameW, measureCtx.measureText(row.fullName).width + 24);
      if (row.note?.trim()) hasNote = true;
    }
  }

  const colWidths = [
    56, // STT
    Math.min(250, Math.max(195, Math.ceil(maxNameW))), // HỌ VÀ TÊN
    90, // ĐIỂM KT
    280, // NHẬN XÉT BÀI TẬP
    158, // HỌC BÙ
    158, // TĂNG CƯỜNG
    hasNote ? 160 : 120, // GHI CHÚ
  ];

  const chunks = chunkRows(input.rows, Math.max(1, pageSize));
  const totalPages = chunks.length;

  const images: GeneratedCheckoutImage[] = [];
  for (let i = 0; i < chunks.length; i++) {
    const img = await renderReportPageToImage({
      branchName: input.branchName,
      className: input.className,
      sessionDate: input.sessionDate,
      startTime: input.startTime,
      rows: chunks[i],
      pageIndex: i,
      totalPages,
      totalStudents: input.rows.length,
      colWidths,
    });
    images.push(img);
  }

  return images;
}
