import { SHOP_DIVISIONS, type ShopDivisionSlug } from '@/shop/shop-divisions';
import {
  LISTING_LIST_STATUS_LABELS,
  LISTING_LIST_STATUSES,
  type ListingListStatus,
} from 'lib/constants/listings';

const STATUS_TABS = [
  { value: null, label: 'All', countKey: 'all' as const },
  ...LISTING_LIST_STATUSES.map((status) => ({
    value: status,
    label: LISTING_LIST_STATUS_LABELS[status],
    countKey: status,
  })),
];

export type ListingStatusFilter = ListingListStatus | null;

export type ListingStatusCounts = Record<'all' | ListingListStatus, number>;

export const EMPTY_LISTING_STATUS_COUNTS = {
  all: 0,
  active: 0,
  draft: 0,
  sold_out: 0,
  hidden: 0,
} as const satisfies ListingStatusCounts;

export default function ListingsFilters({
  searchText,
  onSearchTextChange,
  division,
  onDivisionChange,
  status,
  onStatusChange,
  statusCounts,
}: {
  searchText: string;
  onSearchTextChange: (value: string) => void;
  division: ShopDivisionSlug | null;
  onDivisionChange: (division: ShopDivisionSlug | null) => void;
  status: ListingStatusFilter;
  onStatusChange: (status: ListingStatusFilter) => void;
  statusCounts: ListingStatusCounts;
}) {
  return (
    <div className="flex flex-col gap-3.5 rounded-2xl border border-[#e6e0d8] bg-white px-[18px] py-4">
      <div className="flex flex-wrap items-center gap-3">
        <label className="relative flex min-w-[280px] flex-1">
          <span className="sr-only">Search listings</span>
          <svg
            width="16"
            height="16"
            viewBox="0 0 24 24"
            fill="none"
            stroke="#6b645d"
            strokeWidth="2.2"
            strokeLinecap="round"
            aria-hidden="true"
            className="absolute top-3 left-3"
          >
            <circle cx="11" cy="11" r="7" />
            <path d="M20 20l-3.5-3.5" />
          </svg>
          <input
            type="search"
            value={searchText}
            placeholder="Search by title…"
            onChange={(event) => onSearchTextChange(event.target.value)}
            className="h-10 w-full rounded-[10px] border border-[#ddd5cb] bg-[#fcfbf9] pr-3 pl-9 text-sm text-[#2b2826] focus-visible:outline-3 focus-visible:outline-offset-2 focus-visible:outline-[#3d3935]"
          />
        </label>
        <div
          role="group"
          aria-label="Status"
          className="flex flex-wrap gap-1 rounded-xl bg-[#f3f6f0] p-1"
        >
          {STATUS_TABS.map((tab) => {
            const selected = status === tab.value;
            return (
              <button
                key={tab.label}
                type="button"
                aria-pressed={selected}
                onClick={() => onStatusChange(tab.value)}
                className={`inline-flex h-8 cursor-pointer items-center gap-1.5 rounded-[9px] border-0 px-3 text-[13px] font-extrabold ${
                  selected
                    ? 'bg-white text-[#2b2826] shadow-[0_1px_3px_rgba(40,35,30,0.15)]'
                    : 'bg-transparent text-[#6b645d]'
                }`}
              >
                {tab.label}
                <span
                  className={`text-[11px] font-extrabold ${
                    selected ? 'text-[#6b645d]' : 'text-[#8a837c]'
                  }`}
                >
                  {statusCounts[tab.countKey]}
                </span>
              </button>
            );
          })}
        </div>
      </div>
      <div role="group" aria-label="Category" className="flex flex-wrap gap-2">
        <CategoryPill
          label="All"
          selected={division === null}
          onClick={() => onDivisionChange(null)}
        />
        {SHOP_DIVISIONS.map((shopDivision) => (
          <CategoryPill
            key={shopDivision.slug}
            label={shopDivision.label}
            selected={division === shopDivision.slug}
            onClick={() => onDivisionChange(shopDivision.slug)}
          />
        ))}
      </div>
    </div>
  );
}

function CategoryPill({
  label,
  selected,
  onClick,
}: {
  label: string;
  selected: boolean;
  onClick: () => void;
}) {
  return (
    <button
      type="button"
      aria-pressed={selected}
      onClick={onClick}
      className={`h-[34px] cursor-pointer rounded-full px-3.5 text-[13px] font-extrabold ${
        selected
          ? 'border border-[#3d3935] bg-[#3d3935] text-white'
          : 'border border-[#ddd5cb] bg-white text-[#4a443f]'
      }`}
    >
      {label}
    </button>
  );
}
