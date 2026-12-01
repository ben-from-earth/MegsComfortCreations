import {
  DATE_RANGES,
  type DateRange,
} from '@/profile/shop-dashboard/sample-data';

export default function DateRangeControl({
  value,
  onChange,
}: {
  value: DateRange;
  onChange: (range: DateRange) => void;
}) {
  return (
    <div className="flex flex-col items-end gap-1.5">
      <div
        role="group"
        aria-label="Date range"
        className="inline-flex gap-1 rounded-full bg-[#ebe2d3] p-1"
      >
        {DATE_RANGES.map((range) => {
          const active = range.id === value;
          return (
            <button
              key={range.id}
              type="button"
              aria-pressed={active}
              onClick={() => onChange(range.id)}
              className={`h-9 cursor-pointer rounded-full border-0 px-4 text-[13px] font-extrabold transition-colors ${
                active
                  ? 'bg-white text-[#1f1b18] shadow-[0_1px_3px_rgba(43,48,40,.18)]'
                  : 'bg-transparent text-[#5b5047] hover:text-[#1f1b18]'
              }`}
            >
              {range.label}
            </button>
          );
        })}
      </div>
      <p className="m-0 text-xs font-semibold text-[#7a6d62]">
        Compared with the same period last year
      </p>
    </div>
  );
}
