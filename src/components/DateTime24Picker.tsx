'use client';

interface DateTime24PickerProps {
  value: string;
  onChange: (val: string) => void;
  className?: string;
}

const HOURS = Array.from({ length: 24 }, (_, i) => String(i).padStart(2, '0'));
const MINUTES = Array.from({ length: 12 }, (_, i) => String(i * 5).padStart(2, '0'));

function parseParts(raw: string): { date: string; hour: string; minute: string } {
  const s = (raw || '').trim();
  const m = s.match(/^(\d{4}-\d{2}-\d{2})[ T](\d{1,2}):(\d{1,2})/);
  if (m) {
    return {
      date: m[1],
      hour: m[2].padStart(2, '0'),
      minute: m[3].padStart(2, '0'),
    };
  }
  const dOnly = s.match(/^(\d{4}-\d{2}-\d{2})/);
  if (dOnly) return { date: dOnly[1], hour: '12', minute: '00' };
  return { date: '', hour: '12', minute: '00' };
}

export default function DateTime24Picker({ value, onChange, className = '' }: DateTime24PickerProps) {
  const { date, hour, minute } = parseParts(value);

  const emit = (d: string, h: string, mi: string) => {
    if (!d) {
      onChange('');
      return;
    }
    onChange(`${d} ${h}:${mi}`);
  };

  return (
    <div className={`flex items-center gap-1 ${className}`}>
      <input
        type="date"
        value={date}
        onChange={(e) => emit(e.target.value, hour, minute)}
        className="min-w-0 flex-1 rounded border border-slate-300 bg-white px-1.5 py-1 text-xs text-slate-800 focus:border-blue-500 focus:outline-none"
      />
      <select
        value={hour}
        disabled={!date}
        onChange={(e) => emit(date, e.target.value, minute)}
        className="rounded border border-slate-300 bg-white px-1 py-1 text-xs text-slate-800 focus:border-blue-500 focus:outline-none disabled:bg-slate-100"
      >
        {HOURS.map((h) => (
          <option key={h} value={h}>
            {h}
          </option>
        ))}
      </select>
      <span className="text-xs font-semibold text-slate-500">:</span>
      <select
        value={minute}
        disabled={!date}
        onChange={(e) => emit(date, hour, e.target.value)}
        className="rounded border border-slate-300 bg-white px-1 py-1 text-xs text-slate-800 focus:border-blue-500 focus:outline-none disabled:bg-slate-100"
      >
        {MINUTES.includes(minute) ? null : <option value={minute}>{minute}</option>}
        {MINUTES.map((mi) => (
          <option key={mi} value={mi}>
            {mi}
          </option>
        ))}
      </select>
    </div>
  );
}
