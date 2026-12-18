"use client";

export default function GlobalError({
  error,
  reset,
}: {
  error: Error & { digest?: string };
  reset: () => void;
}) {
  return (
    <html lang="en">
      <body style={{ padding: 24, fontFamily: "sans-serif" }}>
        <h2>Something went wrong</h2>
        <p>{error?.message}</p>
        <button
          type="button"
          onClick={() => reset()}
          style={{
            marginTop: 12,
            padding: "8px 14px",
            borderRadius: 6,
            border: "1px solid #cbd5e1",
            cursor: "pointer",
          }}
        >
          Try again
        </button>
      </body>
    </html>
  );
}
