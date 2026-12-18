'use client';

export default function GlobalError({
  reset,
}: {
  error: Error & { digest?: string };
  reset: () => void;
}) {
  return (
    <html lang="vi">
      <body style={{ padding: 24, fontFamily: 'sans-serif' }}>
        <h2>Đã xảy ra lỗi không mong muốn</h2>
        <button onClick={() => reset()} style={{ padding: '6px 12px', cursor: 'pointer' }}>
          Thử lại
        </button>
      </body>
    </html>
  );
}
