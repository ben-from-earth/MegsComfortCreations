const PILL_STYLES = {
  active: { background: '#e3e9df', color: '#3f5637', label: 'Active' },
  draft: { background: '#efebe5', color: '#4a443f', label: 'Draft' },
  sold_out: { background: '#f7e3dc', color: '#9a3b26', label: 'Sold out' },
  hidden: { background: '#e9e6f2', color: '#4b3f8a', label: 'Hidden' },
} as const;

export type ListingPillStatus = keyof typeof PILL_STYLES;

export default function ListingStatusPill({
  status,
}: {
  status: ListingPillStatus;
}) {
  const style = PILL_STYLES[status];
  return (
    <span
      className="inline-flex items-center rounded-full px-2.5 py-1 text-xs font-extrabold"
      style={{ background: style.background, color: style.color }}
    >
      {style.label}
    </span>
  );
}
