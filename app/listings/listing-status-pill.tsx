import {
  LISTING_LIST_STATUS_LABELS,
  type ListingListStatus,
} from 'lib/constants/listings';

const PILL_STYLES = {
  active: { background: '#e3e9df', color: '#3f5637' },
  draft: { background: '#efebe5', color: '#4a443f' },
  sold_out: { background: '#f7e3dc', color: '#9a3b26' },
  hidden: { background: '#e9e6f2', color: '#4b3f8a' },
} as const satisfies Record<ListingListStatus, { background: string; color: string }>;

export default function ListingStatusPill({
  status,
}: {
  status: ListingListStatus;
}) {
  const style = PILL_STYLES[status];
  return (
    <span
      className="inline-flex items-center rounded-full px-2.5 py-1 text-xs font-extrabold"
      style={{ background: style.background, color: style.color }}
    >
      {LISTING_LIST_STATUS_LABELS[status]}
    </span>
  );
}
