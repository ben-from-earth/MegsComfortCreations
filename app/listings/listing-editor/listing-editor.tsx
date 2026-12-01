'use client';

import { useEffect, useState, type ReactNode } from 'react';
import Link from 'next/link';
import { useRouter } from 'next/navigation';
import { FormProvider, useForm } from 'react-hook-form';
import { standardSchemaResolver } from '@hookform/resolvers/standard-schema';
import { TRPCClientError } from '@trpc/client';
import {
  listingFormSchema,
  type ListingFormValues,
} from '@/listings/listing-form-schema';
import { profileTabHref } from 'lib/auth/profile-tabs';
import { trpc } from 'lib/trpc/client';
import DeleteListing from './delete-listing-dialog';
import DetailsCard, { NewListingUrl, SavedListingUrl } from './details-card';
import OptionsCard from './options-card';
import PersonalizationCard from './personalization-card';
import PhotosCard from './photos-card';
import PriceInventoryCard from './price-inventory-card';
import ShippingCard from './shipping-card';
import VisibilityCard from './visibility-card';

const SAVE_FAILED_MESSAGE = 'Couldn’t save. Try again.';

function saveErrorMessage(error: unknown) {
  if (error instanceof TRPCClientError && error.data?.code === 'CONFLICT') {
    return error.message;
  }
  return SAVE_FAILED_MESSAGE;
}

export default function ListingEditor({
  listingId,
  initialValues,
}: {
  listingId: string | null;
  initialValues: ListingFormValues;
}) {
  const router = useRouter();
  const utils = trpc.useUtils();
  const { mutateAsync: createListing } = trpc.listings.create.useMutation();
  const { mutateAsync: updateListing } = trpc.listings.update.useMutation();
  const [saveError, setSaveError] = useState<string | null>(null);
  const [hasSaved, setHasSaved] = useState(false);
  const [unsavedListingKey] = useState(() => crypto.randomUUID());

  const form = useForm<ListingFormValues>({
    resolver: standardSchemaResolver(listingFormSchema),
    defaultValues: initialValues,
    mode: 'onSubmit',
    reValidateMode: 'onChange',
  });
  const { isDirty, isSubmitting } = form.formState;

  useEffect(() => {
    if (!isDirty) {
      return;
    }
    const warnBeforeLeaving = (event: BeforeUnloadEvent) => {
      event.preventDefault();
    };
    window.addEventListener('beforeunload', warnBeforeLeaving);
    return () => window.removeEventListener('beforeunload', warnBeforeLeaving);
  }, [isDirty]);

  const onSubmit = async (values: ListingFormValues) => {
    setSaveError(null);
    setHasSaved(false);
    try {
      if (listingId === null) {
        const created = await createListing(values);
        form.reset({ ...values, slug: created.slug });
        await utils.listings.list.invalidate();
        router.replace(`/listings/${created.id}`);
        return;
      }

      const updated = await updateListing({ id: listingId, listing: values });
      form.reset({ ...values, slug: updated.slug });
      setHasSaved(true);
      await Promise.all([
        utils.listings.list.invalidate(),
        utils.listings.get.invalidate({ id: listingId }),
      ]);
    } catch (error) {
      setSaveError(saveErrorMessage(error));
    }
  };

  const saveLabel = isSubmitting
    ? 'Saving…'
    : listingId === null
      ? 'Create listing'
      : 'Save changes';

  return (
    <FormProvider {...form}>
      <form
        noValidate
        onSubmit={form.handleSubmit(onSubmit)}
        className="flex w-full flex-col gap-[18px]"
      >
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-col gap-1">
            <Link
              href={profileTabHref('listings')}
              className="inline-flex items-center gap-1 text-[13px] font-extrabold text-[#4a443f] no-underline"
            >
              <svg
                width="14"
                height="14"
                viewBox="0 0 24 24"
                fill="none"
                stroke="currentColor"
                strokeWidth="2.6"
                strokeLinecap="round"
                strokeLinejoin="round"
                aria-hidden="true"
              >
                <path d="M15 6l-6 6 6 6" />
              </svg>
              All listings
            </Link>
            <div className="flex flex-wrap items-center gap-3">
              <h1 className="m-0 text-[28px] font-black">
                {listingId === null ? 'New listing' : 'Edit listing'}
              </h1>
              {isDirty ? (
                <span className="inline-flex h-6 items-center rounded-full border border-[#c9973f] bg-[#fffaf0] px-2.5 text-xs font-extrabold text-[#8a6420]">
                  Unsaved changes
                </span>
              ) : null}
            </div>
          </div>
          <div className="flex flex-col items-end gap-1.5">
            <div className="flex flex-wrap gap-2.5">
              <button
                type="button"
                disabled
                className="inline-flex h-11 cursor-not-allowed items-center gap-2 rounded-[10px] border border-[#ddd5cb] bg-white px-4 text-sm font-extrabold text-[#2b2826] opacity-50"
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
                  <path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12z" />
                  <circle cx="12" cy="12" r="3" />
                </svg>
                Preview in shop
              </button>
              <button
                type="submit"
                disabled={isSubmitting}
                className="inline-flex h-11 cursor-pointer items-center gap-2 rounded-[10px] border-0 bg-[#3d3935] px-[18px] text-sm font-extrabold text-white focus-visible:outline-3 focus-visible:outline-offset-2 focus-visible:outline-[#3d3935] disabled:cursor-not-allowed disabled:opacity-60"
              >
                {saveLabel}
              </button>
            </div>
            {saveError ? (
              <span className="text-[13px] font-bold text-[#9a3b26]">
                {saveError}
              </span>
            ) : hasSaved && !isDirty ? (
              <span className="text-[13px] font-bold text-[#3f5637]">Saved</span>
            ) : null}
          </div>
        </div>

        <div className="flex flex-wrap items-start gap-5">
          <EditorColumn className="flex-[999_1_640px]">
            <PhotosCard listingKey={listingId ?? unsavedListingKey} />
            <DetailsCard
              urlField={listingId === null ? <NewListingUrl /> : <SavedListingUrl />}
            />
            <OptionsCard />
            <PersonalizationCard />
          </EditorColumn>
          <EditorColumn className="flex-[1_1_320px]">
            <VisibilityCard />
            <PriceInventoryCard />
            <ShippingCard />
            {listingId !== null ? <DeleteListing listingId={listingId} /> : null}
          </EditorColumn>
        </div>
      </form>
    </FormProvider>
  );
}

function EditorColumn({
  className,
  children,
}: {
  className: string;
  children: ReactNode;
}) {
  return (
    <div className={`flex min-w-0 flex-col gap-[18px] ${className}`}>
      {children}
    </div>
  );
}
