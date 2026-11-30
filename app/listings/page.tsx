'use client';

import { useEffect, useState } from 'react';
import Link from 'next/link';
import { usePathname, useRouter, useSearchParams } from 'next/navigation';
import LoadingWidget from '@/components/shared/loading-widget';
import ListingsFilters, {
  EMPTY_LISTING_STATUS_COUNTS,
} from '@/listings/listings-filters';
import ListingsTable, {
  PlusIcon,
  newListingClassName,
} from '@/listings/listings-table';
import { SHOP_DIVISION_SLUGS, type ShopDivisionSlug } from '@/shop/shop-divisions';
import {
  LISTING_LIST_STATUSES,
  type ListingListStatus,
} from 'lib/constants/listings';
import { trpc } from 'lib/trpc/client';

function isDivision(value: string | null): value is ShopDivisionSlug {
  return SHOP_DIVISION_SLUGS.some((slug) => slug === value);
}

function isStatus(value: string | null): value is ListingListStatus {
  return LISTING_LIST_STATUSES.some((status) => status === value);
}

function listingsHref(
  pathname: string,
  searchParams: URLSearchParams,
  updates: Record<string, string | null>,
) {
  const params = new URLSearchParams(searchParams.toString());
  for (const [key, value] of Object.entries(updates)) {
    if (value) {
      params.set(key, value);
    } else {
      params.delete(key);
    }
  }
  const next = params.toString();
  return next ? `${pathname}?${next}` : pathname;
}

export default function ListingsPage() {
  const router = useRouter();
  const pathname = usePathname();
  const searchParams = useSearchParams();
  const queryFromUrl = searchParams.get('q') ?? '';
  const divisionParam = searchParams.get('division');
  const statusParam = searchParams.get('status');
  const division = isDivision(divisionParam) ? divisionParam : null;
  const status = isStatus(statusParam) ? statusParam : null;
  const [searchText, setSearchText] = useState(queryFromUrl);

  useEffect(() => {
    setSearchText(queryFromUrl);
  }, [queryFromUrl]);

  useEffect(() => {
    if (searchText === queryFromUrl) {
      return;
    }
    const timeout = window.setTimeout(() => {
      router.replace(listingsHref(pathname, searchParams, { q: searchText || null }));
    }, 250);
    return () => window.clearTimeout(timeout);
  }, [searchText, queryFromUrl, pathname, router, searchParams]);

  const replaceFilter = (key: 'division' | 'status', value: string | null) => {
    router.replace(listingsHref(pathname, searchParams, { [key]: value }));
  };

  const listQuery = trpc.listings.list.useQuery({
    query: queryFromUrl || undefined,
    division: division ?? undefined,
    status: status ?? undefined,
  });

  const totals = listQuery.data?.totals;

  return (
    <main className="mx-auto flex w-full max-w-[1360px] flex-col gap-5 px-10 pt-8 pb-14">
      <div className="flex flex-wrap items-end justify-between gap-4">
        <div>
          <h1 className="m-0 text-[30px] font-black">Listings</h1>
          {totals ? (
            <p className="mt-1 mb-0 text-sm font-semibold text-[#6b645d]">
              {totals.all} listings · {totals.active} live in the shop ·{' '}
              {totals.draft} drafts
            </p>
          ) : null}
        </div>
        <Link href="/listings/new" className={newListingClassName}>
          <PlusIcon />
          New listing
        </Link>
      </div>

      <ListingsFilters
        searchText={searchText}
        onSearchTextChange={setSearchText}
        division={division}
        onDivisionChange={(next) => replaceFilter('division', next)}
        status={status}
        onStatusChange={(next) => replaceFilter('status', next)}
        statusCounts={listQuery.data?.statusCounts ?? EMPTY_LISTING_STATUS_COUNTS}
      />

      {listQuery.isLoading ? <LoadingWidget message="Loading listings" /> : null}
      {listQuery.error ? (
        <p className="m-0 text-sm font-semibold text-[#9a3b26]">
          Couldn’t load listings. Try again.
        </p>
      ) : null}
      {listQuery.data ? (
        <ListingsTable
          rows={listQuery.data.rows}
          emptyDatabase={listQuery.data.totals.all === 0}
        />
      ) : null}
    </main>
  );
}
