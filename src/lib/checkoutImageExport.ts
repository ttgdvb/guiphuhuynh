import type { StaffCheckoutsExportInput, StaffCheckoutExportRow } from './excelExport';
import { formatDisplayDate, formatFileDate } from './reportLogic';

export const DEFAULT_CHECKOUT_IMAGE_PAGE_SIZE = 10;

export interface GeneratedCheckoutImage {
  pageIndex: number;
  totalPages: number;
  startStt: number;
  endStt: number;
  rowCount: number;
  filename: string;
  dataUrl: string;
  blob: Blob;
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

function chunkRows<T>(rows: T[], size: number): T[][] {
  const chunks: T[][] = [];
  for (let i = 0; i < rows.length; i += size) {
    chunks.push(rows.slice(i, i + size));
  }
  return chunks;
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

async function renderCheckoutPageToImage(params: {
  branchName: string;
  workDate: string;
  sessionLabel?: string;
  rows: StaffCheckoutExportRow[];
  pageIndex: number;
  totalPages: number;
  reportedCount: number;
  totalStaffCount: number;
  nameColWidth: number;
}): Promise<GeneratedCheckoutImage> {
  const {
    branchName,
    workDate,
    sessionLabel,
    rows,
    pageIndex,
    totalPages,
    reportedCount,
    totalStaffCount,
    nameColWidth,
  } = params;

  const scale = 2;
  const paddingX = 24;
  const paddingTop = 24;
  const paddingBottom = 20;

  const sttColWidth = 68;
  const timeColWidth = 136;
  const tableWidth = sttColWidth + nameColWidth + timeColWidth;

  const titleRow1Height = 42;
  const titleRow2Height = 32;
  const headerHeight = 38;
  const dataRowHeight = 36;
  const footerHeight = 30;

  const canvasWidth = tableWidth + paddingX * 2;
  const canvasHeight =
    paddingTop +
    titleRow1Height +
    titleRow2Height +
    headerHeight +
    rows.length * dataRowHeight +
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

  const fontSerif = '"Times New Roman", Times, Georgia, serif';
  const fontSans = 'system-ui, -apple-system, "Segoe UI", Roboto, sans-serif';

  // Row 1 & Row 2: Yellow banner
  ctx.fillStyle = '#FEF08A';
  ctx.fillRect(x0, y, tableWidth, titleRow1Height + titleRow2Height);

  // Banner border
  ctx.strokeStyle = '#1E293B';
  ctx.lineWidth = 1;
  ctx.strokeRect(x0 + 0.5, y + 0.5, tableWidth - 1, titleRow1Height + titleRow2Height - 1);

  const branchTitle = branchName ? ` · ${branchName.toUpperCase()}` : '';
  ctx.fillStyle = '#DC2626';
  ctx.font = `bold 16px ${fontSerif}`;
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillText(
    fitTextToWidth(ctx, `BÁO CÁO GIỜ VỀ NHÂN SỰ${branchTitle}`, tableWidth - 24),
    x0 + tableWidth / 2,
    y + titleRow1Height / 2 + 2,
  );

  y += titleRow1Height;

  const sessionPrefix = sessionLabel ? `BUỔI ${sessionLabel.toUpperCase()} · ` : '';
  const pageSuffix = totalPages > 1 ? ` · TRANG ${pageIndex + 1}/${totalPages}` : '';
  ctx.font = `bold 13px ${fontSerif}`;
  ctx.fillText(
    `${sessionPrefix}NGÀY ${formatDisplayDate(workDate)}${pageSuffix}`,
    x0 + tableWidth / 2,
    y + titleRow2Height / 2 - 1,
  );

  y += titleRow2Height;

  // Row 3: Mint green table header
  ctx.fillStyle = '#C8F7DC';
  ctx.fillRect(x0, y, tableWidth, headerHeight);

  const colXs = [x0, x0 + sttColWidth, x0 + sttColWidth + nameColWidth, x0 + tableWidth];
  const headers = ['STT', 'HỌ TÊN', 'GIỜ VỀ'];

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
  ctx.textBaseline = 'middle';
  headers.forEach((label, idx) => {
    const colStart = colXs[idx];
    const colEnd = colXs[idx + 1];
    ctx.textAlign = 'center';
    ctx.fillText(label, (colStart + colEnd) / 2, y + headerHeight / 2);
  });

  y += headerHeight;

  // Data rows
  rows.forEach((row, index) => {
    const rowY = y + index * dataRowHeight;

    ctx.fillStyle = index % 2 === 1 ? '#F8FAFC' : '#FFFFFF';
    ctx.fillRect(x0, rowY, tableWidth, dataRowHeight);

    ctx.strokeStyle = '#334155';
    ctx.lineWidth = 1;
    ctx.strokeRect(x0 + 0.5, rowY + 0.5, tableWidth - 1, dataRowHeight - 1);

    for (let c = 1; c < colXs.length - 1; c++) {
      ctx.beginPath();
      ctx.moveTo(colXs[c] + 0.5, rowY);
      ctx.lineTo(colXs[c] + 0.5, rowY + dataRowHeight);
      ctx.stroke();
    }

    // STT
    ctx.fillStyle = '#334155';
    ctx.font = `13px ${fontSerif}`;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(String(row.stt), colXs[0] + sttColWidth / 2, rowY + dataRowHeight / 2);

    // HỌ TÊN
    ctx.fillStyle = '#0F172A';
    ctx.font = `bold 14px ${fontSerif}`;
    ctx.textAlign = 'left';
    ctx.fillText(
      fitTextToWidth(ctx, row.fullName, nameColWidth - 24),
      colXs[1] + 12,
      rowY + dataRowHeight / 2,
    );

    // GIỜ VỀ
    ctx.fillStyle = row.checkoutTime ? '#0F172A' : '#94A3B8';
    ctx.font = row.checkoutTime ? `bold 14px ${fontSerif}` : `13px ${fontSerif}`;
    ctx.textAlign = 'center';
    ctx.fillText(
      row.checkoutTime || '',
      colXs[2] + timeColWidth / 2,
      rowY + dataRowHeight / 2,
    );
  });

  y += rows.length * dataRowHeight;

  // Footer note
  const startStt = rows[0]?.stt ?? 1;
  const endStt = rows[rows.length - 1]?.stt ?? startStt;
  ctx.fillStyle = '#475569';
  ctx.font = `11px ${fontSans}`;
  ctx.textAlign = 'left';
  ctx.textBaseline = 'middle';
  ctx.fillText(
    `STT ${startStt}–${endStt} · Đã báo giờ về: ${reportedCount}/${totalStaffCount} nhân sự`,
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

  const safeBranch = sanitizeSegment(branchName) || 'Co_so';
  const safeSession = sessionLabel ? `_${sanitizeSegment(sessionLabel)}` : '';
  const datePart = formatFileDate(workDate);
  const pagePart =
    totalPages > 1 ? `_Trang_${pageIndex + 1}-${totalPages}` : '';
  const filename = `Bao_gio_ve${safeSession}_${safeBranch}_${datePart}${pagePart}.png`;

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

export async function exportStaffCheckoutsToImages(
  input: StaffCheckoutsExportInput,
  pageSize = DEFAULT_CHECKOUT_IMAGE_PAGE_SIZE,
): Promise<GeneratedCheckoutImage[]> {
  if (input.rows.length === 0) {
    throw new Error('Không có dữ liệu giờ về để xuất file ảnh.');
  }

  // Ensure fonts have loaded and measure max name width across all rows so every page aligns identically
  if (typeof document !== 'undefined' && document.fonts?.ready) {
    await document.fonts.ready;
  }

  const measureCanvas = document.createElement('canvas');
  const measureCtx = measureCanvas.getContext('2d');
  let maxNameTextWidth = 220;
  if (measureCtx) {
    measureCtx.font = 'bold 14px "Times New Roman", Times, Georgia, serif';
    for (const row of input.rows) {
      maxNameTextWidth = Math.max(maxNameTextWidth, measureCtx.measureText(row.fullName).width);
    }
  }
  const nameColWidth = Math.min(380, Math.max(260, Math.ceil(maxNameTextWidth + 32)));

  const reportedCount = input.rows.filter((r) => Boolean(r.checkoutTime?.trim())).length;
  const chunks = chunkRows(input.rows, Math.max(1, pageSize));
  const totalPages = chunks.length;

  const images: GeneratedCheckoutImage[] = [];
  for (let i = 0; i < chunks.length; i++) {
    const img = await renderCheckoutPageToImage({
      branchName: input.branchName,
      workDate: input.workDate,
      sessionLabel: input.sessionLabel,
      rows: chunks[i],
      pageIndex: i,
      totalPages,
      reportedCount,
      totalStaffCount: input.rows.length,
      nameColWidth,
    });
    images.push(img);
  }

  return images;
}

export function downloadCheckoutImage(image: GeneratedCheckoutImage): void {
  const url = URL.createObjectURL(image.blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = image.filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export async function downloadAllCheckoutImages(
  images: GeneratedCheckoutImage[],
): Promise<void> {
  for (let i = 0; i < images.length; i++) {
    downloadCheckoutImage(images[i]);
    if (i < images.length - 1) {
      await new Promise((resolve) => setTimeout(resolve, 260));
    }
  }
}
