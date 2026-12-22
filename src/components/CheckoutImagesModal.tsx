import { useEffect, useState } from 'react';
import { Check, Copy, Download, Images, X } from 'lucide-react';
import {
  downloadAllCheckoutImages,
  downloadCheckoutImage,
  type GeneratedCheckoutImage,
} from '../lib/checkoutImageExport';

const DEFAULT_PAGE_SIZE_OPTIONS = [10, 20, 30];

interface CheckoutImagesModalProps {
  images: GeneratedCheckoutImage[];
  sessionLabel?: string;
  title?: string;
  itemUnitLabel?: string;
  wide?: boolean;
  pageSize?: number;
  pageSizeOptions?: number[];
  onPageSizeChange?: (nextSize: number) => void;
  regenerating?: boolean;
  onClose: () => void;
}

export function CheckoutImagesModal({
  images,
  sessionLabel,
  title,
  itemUnitLabel = 'nhân sự',
  wide = false,
  pageSize = 10,
  pageSizeOptions = DEFAULT_PAGE_SIZE_OPTIONS,
  onPageSizeChange,
  regenerating = false,
  onClose,
}: CheckoutImagesModalProps) {
  const [copiedPage, setCopiedPage] = useState<number | null>(null);
  const [downloadingAll, setDownloadingAll] = useState(false);

  const canCopyImage =
    typeof navigator !== 'undefined' &&
    typeof navigator.clipboard?.write === 'function' &&
    typeof ClipboardItem !== 'undefined';

  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        onClose();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [onClose]);

  if (images.length === 0) return null;

  const handleCopy = async (image: GeneratedCheckoutImage) => {
    if (!canCopyImage) return;
    try {
      await navigator.clipboard.write([
        new ClipboardItem({ 'image/png': image.blob }),
      ]);
      setCopiedPage(image.pageIndex);
      setTimeout(() => {
        setCopiedPage((prev) => (prev === image.pageIndex ? null : prev));
      }, 2000);
    } catch {
      // If clipboard permission is restricted in iframe, user can still download directly
    }
  };

  const handleDownloadAll = async () => {
    if (downloadingAll) return;
    setDownloadingAll(true);
    try {
      await downloadAllCheckoutImages(images);
    } finally {
      setDownloadingAll(false);
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="checkout-images-modal-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/55 p-4"
      onClick={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        className={`w-full ${wide ? 'max-w-5xl' : 'max-w-3xl'} max-h-[90vh] rounded-xl bg-white border border-slate-200 shadow-xl flex flex-col overflow-hidden`}
      >
        <div className="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 bg-white">
          <div className="flex items-center gap-2.5">
            <Images className="w-5 h-5 text-teal-700 shrink-0" aria-hidden="true" />
            <div>
              <h2
                id="checkout-images-modal-title"
                className="text-sm font-bold text-slate-900"
              >
                {title ||
                  `Xuất ảnh báo giờ về${sessionLabel ? ` · Buổi ${sessionLabel}` : ''}`}{' '}
                ({images.length} ảnh · tối đa {pageSize} {itemUnitLabel}/ảnh)
              </h2>
              <p className="text-xs text-slate-500">
                Nếu trình duyệt chặn tải nhiều file cùng lúc, bạn có thể bấm tải hoặc sao chép từng ảnh bên dưới.
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {onPageSizeChange && (
              <div
                role="group"
                aria-label={`Số ${itemUnitLabel} mỗi ảnh`}
                className="inline-flex items-center gap-1 rounded-lg bg-slate-100 p-1"
              >
                <span className="px-2 text-[11px] font-medium text-slate-500 whitespace-nowrap">
                  Số {itemUnitLabel}/ảnh:
                </span>
                {pageSizeOptions.map((size) => {
                  const isActive = size === pageSize;
                  return (
                    <button
                      key={size}
                      type="button"
                      disabled={regenerating}
                      onClick={() => {
                        if (!isActive) onPageSizeChange(size);
                      }}
                      className={`h-7 min-w-[34px] px-2 rounded-md text-xs font-mono-tabular font-semibold transition-colors whitespace-nowrap disabled:opacity-60 ${
                        isActive
                          ? 'bg-white text-teal-700 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      {size}
                    </button>
                  );
                })}
              </div>
            )}
            <button
              type="button"
              onClick={() => void handleDownloadAll()}
              disabled={downloadingAll || regenerating}
              className="h-9 inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-3.5 text-xs font-semibold text-white hover:bg-teal-800 transition-colors disabled:opacity-60 whitespace-nowrap"
            >
              <Download className="w-3.5 h-3.5" aria-hidden="true" />
              {regenerating
                ? 'Đang tạo lại...'
                : downloadingAll
                  ? 'Đang tải...'
                  : images.length > 1
                    ? `Tải tất cả (${images.length} ảnh)`
                    : 'Tải ảnh'}
            </button>
            <button
              type="button"
              onClick={onClose}
              aria-label="Đóng"
              className="h-9 w-9 inline-flex items-center justify-center rounded-lg border border-slate-200 text-slate-500 hover:bg-slate-50 hover:text-slate-700"
            >
              <X className="w-4 h-4" aria-hidden="true" />
            </button>
          </div>
        </div>

        <div className="flex-1 overflow-y-auto p-5 bg-slate-50 space-y-5">
          {images.map((img) => {
            const isCopied = copiedPage === img.pageIndex;
            return (
              <div
                key={img.filename}
                className="rounded-xl border border-slate-200 bg-white overflow-hidden shadow-xs"
              >
                <div className="px-4 py-2.5 border-b border-slate-100 flex flex-wrap items-center justify-between gap-2 bg-slate-50/70">
                  <div className="text-xs font-semibold text-slate-800">
                    Ảnh {img.pageIndex + 1}/{img.totalPages}{' '}
                    <span className="font-normal text-slate-500">
                      (STT {img.startStt}–{img.endStt} · {img.rowCount} {itemUnitLabel})
                    </span>
                  </div>

                  <div className="flex items-center gap-2">
                    {canCopyImage && (
                      <button
                        type="button"
                        onClick={() => void handleCopy(img)}
                        className="h-8 inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white px-2.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
                      >
                        {isCopied ? (
                          <>
                            <Check className="w-3.5 h-3.5 text-teal-700" aria-hidden="true" />
                            <span className="text-teal-700">Đã sao chép</span>
                          </>
                        ) : (
                          <>
                            <Copy className="w-3.5 h-3.5" aria-hidden="true" />
                            <span>Sao chép ảnh</span>
                          </>
                        )}
                      </button>
                    )}

                    <button
                      type="button"
                      onClick={() => downloadCheckoutImage(img)}
                      className="h-8 inline-flex items-center gap-1.5 rounded-lg bg-teal-700 px-3 text-xs font-semibold text-white hover:bg-teal-800 transition-colors whitespace-nowrap"
                    >
                      <Download className="w-3.5 h-3.5" aria-hidden="true" />
                      Tải ảnh {img.pageIndex + 1}
                    </button>
                  </div>
                </div>

                <div className="p-3 bg-slate-100/60 flex justify-center">
                  <img
                    src={img.dataUrl}
                    alt={`${title || 'Báo cáo'} ảnh ${img.pageIndex + 1}/${img.totalPages}`}
                    className="max-w-full h-auto rounded border border-slate-200 bg-white shadow-xs"
                  />
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}
