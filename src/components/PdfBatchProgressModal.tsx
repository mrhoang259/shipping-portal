'use client';

export interface PdfBatchProgress {
  status: 'running' | 'done' | 'error';
  totalFiles: number;
  totalBatches: number;
  currentBatch: number;
  completedFiles: number;
  message?: string;
}

export default function PdfBatchProgressModal({
  progress,
  onClose,
}: {
  progress: PdfBatchProgress | null;
  onClose: () => void;
}) {
  if (!progress) return null;

  const isRunning = progress.status === 'running';
  const isDone = progress.status === 'done';
  const pct =
    progress.totalFiles > 0
      ? Math.min(100, Math.round((progress.completedFiles / progress.totalFiles) * 100))
      : 0;

  return (
    <div className="fixed inset-0 z-[9998] flex items-center justify-center bg-slate-900/45 backdrop-blur-[2px] p-4">
      <div className="w-full max-w-md rounded-xl border border-slate-200 bg-white shadow-2xl overflow-hidden">
        <div
          className={`flex items-center gap-3 px-5 py-4 border-b ${
            isDone
              ? 'bg-emerald-50 border-emerald-100'
              : isRunning
              ? 'bg-sky-50 border-sky-100'
              : 'bg-amber-50 border-amber-100'
          }`}
        >
          <div
            className={`flex h-10 w-10 shrink-0 items-center justify-center rounded-full text-lg font-bold ${
              isDone
                ? 'bg-emerald-100 text-emerald-700'
                : isRunning
                ? 'bg-blue-100 text-blue-600'
                : 'bg-amber-100 text-amber-700'
            }`}
          >
            {isDone ? '✓' : isRunning ? (
              <span className="h-5 w-5 rounded-full border-2 border-blue-600 border-t-transparent animate-spin" />
            ) : '!'}
          </div>
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              {isDone
                ? 'Đã tải xong toàn bộ file PDF'
                : isRunning
                ? 'Đang xuất và tải file PDF...'
                : 'Quá trình xuất PDF tạm dừng'}
            </h3>
            <p
              className={`text-xs mt-0.5 ${
                isDone ? 'text-emerald-700' : isRunning ? 'text-blue-700' : 'text-amber-700'
              }`}
            >
              {isDone
                ? `Hoàn tất ${progress.completedFiles}/${progress.totalFiles} invoice (${progress.totalBatches} lượt)`
                : `Tổng ${progress.totalFiles} invoice · Chia thành ${progress.totalBatches} lượt (mỗi lượt tối đa 5 file)`}
            </p>
          </div>
        </div>

        <div className="px-5 py-4 space-y-3">
          <p className="text-sm text-slate-600 leading-relaxed">
            {isDone
              ? `Hệ thống đã tải xong ${progress.totalFiles} file PDF về máy của anh/chị.`
              : progress.message ||
                `Đang xử lý lượt ${progress.currentBatch}/${progress.totalBatches}. Hệ thống đang tiến hành tải file, xin vui lòng chờ và không đóng trình duyệt.`}
          </p>

          <div className="space-y-1.5">
            <div className="flex justify-between text-xs font-medium text-slate-600">
              <span>
                {isDone
                  ? 'Hoàn tất'
                  : `Lượt ${progress.currentBatch}/${progress.totalBatches} · Đã tải ${progress.completedFiles}/${progress.totalFiles} file`}
              </span>
              <span>{isDone ? '100%' : `${pct}%`}</span>
            </div>
            <div className="h-2 w-full rounded-full bg-slate-100 overflow-hidden">
              <div
                className={`h-full rounded-full transition-all duration-300 ${
                  isDone ? 'bg-emerald-500' : 'bg-blue-600'
                }`}
                style={{ width: `${isDone ? 100 : Math.max(4, pct)}%` }}
              />
            </div>
          </div>
        </div>

        <div className="flex justify-end px-5 py-3 bg-slate-50 border-t border-slate-100">
          {isRunning ? (
            <span className="text-xs text-slate-500 italic">
              Nút xuất PDF đang tạm khóa cho đến khi hoàn tất...
            </span>
          ) : (
            <button
              type="button"
              onClick={onClose}
              className="rounded-lg bg-blue-600 px-4 py-2 text-sm font-medium text-white hover:bg-blue-700 transition cursor-pointer"
            >
              Đóng
            </button>
          )}
        </div>
      </div>
    </div>
  );
}
