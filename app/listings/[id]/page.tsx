'use client';

import Link from 'next/link';
import { useParams } from 'next/navigation';
import LoadingWidget from '@/components/shared/loading-widget';
import ListingEditor from '@/listings/listing-editor/listing-editor';
import { toListingFormValues } from '@/listings/listing-form-schema';
import { trpc } from 'lib/trpc/client';

export default function EditListingPage() {
  const { id } = useParams<{ id: string }>();
  const listingQuery = trpc.listings.get.useQuery({ id }, { retry: false });

  if (listingQuery.isLoading) {
    return <LoadingWidget message="Loading listing" />;
  }

  const errorCode = listingQuery.error?.data?.code;
  const isMissing = errorCode === 'NOT_FOUND' || errorCode === 'BAD_REQUEST';
  if (!listingQuery.data || isMissing) {
    return (
      <main className="mx-auto flex w-full max-w-[1360px] flex-col gap-3 px-10 pt-6 pb-14">
        <Link
          href="/listings"
          className="text-[13px] font-extrabold text-[#4a443f] no-underline"
        >
          ‹ All listings
        </Link>
        <p className="m-0 text-sm font-semibold text-[#9a3b26]">
          {isMissing
            ? 'This listing doesn’t exist.'
            : 'Couldn’t load this listing. Try again.'}
        </p>
      </main>
    );
  }

  return (
    <ListingEditor
      key={id}
      listingId={id}
      initialValues={toListingFormValues(listingQuery.data)}
    />
  );
}
