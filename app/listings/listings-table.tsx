import Link from 'next/link';
import ListingStatusPill from '@/listings/listing-status-pill';
import { SHOP_DIVISIONS, type ShopDivisionSlug } from '@/shop/shop-divisions';
import {
  LOW_STOCK_THRESHOLD,
  type ListingInventoryMode,
  type ListingListStatus,
  type ListingStatus,
} from 'lib/constants/listings';
import { formatPriceCents } from 'lib/helpers/money';

export type ListingTableRow = {
  id: string;
  slug: string;
  title: string;
  division: ShopDivisionSlug;
  status: ListingStatus;
  soldOut: boolean;
  basePriceCents: number;
  hasOptionSurcharge: boolean;
  inventoryMode: ListingInventoryMode;
  stockQuantity: number | null;
  updatedAt: Date;
  coverUrl: string | null;
  optionSummary: string;
};

const updatedThisYear = new Intl.DateTimeFormat('en-US', {
  month: 'short',
  day: 'numeric',
});
const updatedWithYear = new Intl.DateTimeFormat('en-US', {
  month: 'short',
  day: 'numeric',
  year: 'numeric',
});

function formatUpdated(date: Date) {
  const format =
    date.getFullYear() === new Date().getFullYear()
      ? updatedThisYear
      : updatedWithYear;
  return format.format(date);
}

function inventoryText(row: ListingTableRow) {
  if (row.inventoryMode === 'made_to_order' || row.stockQuantity === null) {
    return { text: 'Made to order', emphasized: false };
  }
  if (row.stockQuantity === 0) {
    return { text: '0 in stock', emphasized: true };
  }
  if (row.stockQuantity <= LOW_STOCK_THRESHOLD) {
    return { text: `${row.stockQuantity} in stock · low`, emphasized: true };
  }
  return { text: `${row.stockQuantity} in stock`, emphasized: false };
}

function pillStatus(row: ListingTableRow): ListingListStatus {
  return row.soldOut ? 'sold_out' : row.status;
}

export default function ListingsTable({
  rows,
  emptyDatabase,
}: {
  rows: ListingTableRow[];
  emptyDatabase: boolean;
}) {
  return (
    <div className="overflow-x-auto rounded-2xl border border-[#e6e0d8] bg-white">
      {rows.length === 0 ? (
        <div className="flex flex-col items-center gap-4 px-6 py-16 text-center">
          <p className="m-0 text-sm font-semibold text-[#6b645d]">
            {emptyDatabase
              ? 'No listings yet.'
              : 'No listings match these filters.'}
          </p>
          {emptyDatabase ? (
            <Link href="/listings/new" className={newListingClassName}>
              <PlusIcon />
              New listing
            </Link>
          ) : null}
        </div>
      ) : (
        <table className="w-full min-w-[960px] border-collapse text-sm">
          <thead>
            <tr className="text-left text-[11px] font-extrabold tracking-[0.6px] text-[#6b645d] uppercase">
              <th className="border-b border-[#efe9e2] px-[18px] py-3.5">
                Listing
              </th>
              <th className="border-b border-[#efe9e2] px-3 py-3.5">
                Category
              </th>
              <th className="border-b border-[#efe9e2] px-3 py-3.5 text-right">
                Price
              </th>
              <th className="border-b border-[#efe9e2] px-3 py-3.5">
                Inventory
              </th>
              <th className="border-b border-[#efe9e2] px-3 py-3.5">Status</th>
              <th className="border-b border-[#efe9e2] px-3 py-3.5">Updated</th>
              <th className="border-b border-[#efe9e2] px-[18px] py-3.5">
                <span className="sr-only">Actions</span>
              </th>
            </tr>
          </thead>
          <tbody>
            {rows.map((row) => {
              const inventory = inventoryText(row);
              const divisionLabel =
                SHOP_DIVISIONS.find((item) => item.slug === row.division)
                  ?.label ?? row.division;
              return (
                <tr key={row.id} className="border-b border-[#f3efe9]">
                  <td className="px-[18px] py-2.5">
                    <div className="flex items-center gap-3.5">
                      {row.coverUrl ? (
                        <img
                          src={row.coverUrl}
                          alt=""
                          className="h-[52px] w-[52px] rounded-lg object-cover"
                        />
                      ) : (
                        <span
                          aria-hidden="true"
                          className="h-[52px] w-[52px] rounded-lg bg-[#efebe5]"
                        />
                      )}
                      <span className="flex min-w-0 flex-col gap-0.5">
                        <Link
                          href={`/listings/${row.id}`}
                          className="font-extrabold text-[#2b2826] no-underline"
                        >
                          {row.title}
                        </Link>
                        {row.optionSummary ? (
                          <span className="text-xs font-semibold text-[#6b645d]">
                            {row.optionSummary}
                          </span>
                        ) : null}
                      </span>
                    </div>
                  </td>
                  <td className="px-3 py-2.5 font-semibold whitespace-nowrap text-[#4a443f]">
                    {divisionLabel}
                  </td>
                  <td className="px-3 py-2.5 text-right font-extrabold whitespace-nowrap">
                    {row.hasOptionSurcharge
                      ? `from ${formatPriceCents(row.basePriceCents)}`
                      : formatPriceCents(row.basePriceCents)}
                  </td>
                  <td
                    className={`px-3 py-2.5 whitespace-nowrap ${
                      inventory.emphasized
                        ? 'font-extrabold text-[#9a3b26]'
                        : 'font-semibold text-[#4a443f]'
                    }`}
                  >
                    {inventory.text}
                  </td>
                  <td className="px-3 py-2.5">
                    <ListingStatusPill status={pillStatus(row)} />
                  </td>
                  <td className="px-3 py-2.5 text-[13px] font-semibold whitespace-nowrap text-[#6b645d]">
                    {formatUpdated(row.updatedAt)}
                  </td>
                  <td className="px-[18px] py-2.5 text-right whitespace-nowrap">
                    <Link
                      href={`/listings/${row.id}`}
                      aria-label={`Edit ${row.title}`}
                      className="inline-flex h-9 items-center gap-1.5 rounded-lg border border-[#ddd5cb] bg-white px-3 text-[13px] font-extrabold text-[#2b2826] no-underline"
                    >
                      <svg
                        width="14"
                        height="14"
                        viewBox="0 0 24 24"
                        fill="none"
                        stroke="currentColor"
                        strokeWidth="2.2"
                        strokeLinecap="round"
                        strokeLinejoin="round"
                        aria-hidden="true"
                      >
                        <path d="M14 4l6 6L9 21H3v-6z" />
                      </svg>
                      Edit
                    </Link>
                    <a
                      aria-disabled="true"
                      aria-label={`View ${row.title} in the shop`}
                      title="View in shop"
                      className="ml-1 inline-flex h-9 w-9 items-center justify-center rounded-lg text-[#c4beb6]"
                    >
                      <svg
                        width="16"
                        height="16"
                        viewBox="0 0 24 24"
                        fill="none"
                        stroke="currentColor"
                        strokeWidth="2"
                        strokeLinecap="round"
                        strokeLinejoin="round"
                        aria-hidden="true"
                      >
                        <path d="M14 4h6v6" />
                        <path d="M20 4l-9 9" />
                        <path d="M18 14v5a1 1 0 01-1 1H5a1 1 0 01-1-1V7a1 1 0 011-1h5" />
                      </svg>
                    </a>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      )}
    </div>
  );
}

function PlusIcon() {
  return (
    <svg
      width="16"
      height="16"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2.6"
      strokeLinecap="round"
      aria-hidden="true"
    >
      <path d="M12 5v14M5 12h14" />
    </svg>
  );
}

const newListingClassName =
  'inline-flex h-11 cursor-pointer items-center justify-center gap-2 rounded-[10px] border-0 bg-[#2a4637] px-5 text-base font-extrabold text-white no-underline disabled:cursor-not-allowed disabled:bg-[#e3ddd5] disabled:text-[#5f5851]';

export { newListingClassName, PlusIcon };
