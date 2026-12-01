import { useEffect, useId, useRef, useState } from 'react';
import { useRouter } from 'next/navigation';
import { useFormContext, useWatch } from 'react-hook-form';
import Modal from '@/components/ui/modal';
import type { ListingFormValues } from '@/listings/listing-form-schema';
import { formatPriceCents, parsePriceInput } from 'lib/helpers/money';
import { profileTabHref } from 'lib/auth/profile-tabs';
import { trpc } from 'lib/trpc/client';

const DELETE_FAILED_MESSAGE = 'Couldn’t delete. Try again.';

const buttonClassName =
  'inline-flex h-11 cursor-pointer items-center gap-2 rounded-[10px] px-4.5 font-extrabold focus-visible:outline-3 focus-visible:outline-offset-2 focus-visible:outline-[#3d3935] disabled:cursor-not-allowed disabled:opacity-60';

export default function DeleteListing({ listingId }: { listingId: string }) {
  const [isOpen, setIsOpen] = useState(false);
  return (
    <>
      <button
        type="button"
        onClick={() => setIsOpen(true)}
        className="inline-flex h-10 cursor-pointer items-center gap-1.5 self-start rounded-lg border-0 bg-transparent px-3 text-sm font-extrabold text-[#9a3b26]"
      >
        <TrashIcon size={16} />
        Delete listing
      </button>
      {isOpen ? (
        <DeleteListingDialog
          listingId={listingId}
          onCancel={() => setIsOpen(false)}
        />
      ) : null}
    </>
  );
}

function DeleteListingDialog({
  listingId,
  onCancel,
}: {
  listingId: string;
  onCancel: () => void;
}) {
  const router = useRouter();
  const utils = trpc.useUtils();
  const cancelButtonRef = useRef<HTMLButtonElement>(null);
  const headingId = useId();
  const descriptionId = useId();
  const [error, setError] = useState<string | null>(null);
  const { mutateAsync: deleteListing, isPending: isDeleting } =
    trpc.listings.delete.useMutation();
  const { control } = useFormContext<ListingFormValues>();
  const [title, basePrice, images] = useWatch({
    control,
    name: ['title', 'basePrice', 'images'],
  });

  useEffect(() => {
    cancelButtonRef.current?.focus();
  }, []);

  const handleCancel = () => {
    if (!isDeleting) {
      onCancel();
    }
  };

  const handleConfirm = async () => {
    setError(null);
    try {
      await deleteListing({ id: listingId });
    } catch {
      setError(DELETE_FAILED_MESSAGE);
      return;
    }
    await Promise.all([
      utils.listings.list.invalidate(),
      utils.listings.get.invalidate({ id: listingId }, { refetchType: 'none' }),
    ]);
    router.push(profileTabHref('listings'));
  };

  const cover = images[0];
  const priceCents = parsePriceInput(basePrice);

  return (
    <Modal
      role="alertdialog"
      aria-labelledby={headingId}
      aria-describedby={descriptionId}
      onClose={handleCancel}
      onClick={(event) => {
        if (event.target === event.currentTarget) {
          handleCancel();
        }
      }}
    >
      <div className="flex w-115 max-w-full flex-col overflow-hidden rounded-[20px] bg-white shadow-[0_24px_60px_rgba(30,30,25,0.3)]">
        <div className="flex flex-col gap-4.5 px-6.5 pt-6.5 pb-5">
          <div className="flex items-center gap-3.5">
            <span
              aria-hidden="true"
              className="flex h-11 w-11 shrink-0 items-center justify-center rounded-full bg-[#f7e3dc] text-[#9a3b26]"
            >
              <TrashIcon size={22} />
            </span>
            <h2
              id={headingId}
              className="m-0 text-[21px] leading-tight font-extrabold"
            >
              Delete this listing?
            </h2>
          </div>

          <div className="flex items-center gap-3.5 rounded-xl bg-[#f7f4f0] p-3">
            {cover ? (
              <img
                src={cover.url}
                alt={cover.altText || 'Cover photo'}
                className="h-14 w-14 shrink-0 rounded-lg object-cover"
              />
            ) : (
              <span className="h-14 w-14 shrink-0 rounded-lg bg-[#e6e0d8]" />
            )}
            <div className="flex min-w-0 flex-col gap-0.5">
              <span className="text-base font-extrabold">
                {title.trim() || 'Untitled listing'}
              </span>
              {priceCents !== null ? (
                <span className="text-[13px] font-bold text-[#4a443f]">
                  {formatPriceCents(priceCents)}
                </span>
              ) : null}
            </div>
          </div>

          <p
            id={descriptionId}
            className="m-0 text-sm leading-normal text-[#4a443f]"
          >
            This removes it from the shop and the admin list.{' '}
            <strong className="text-[#2b2826]">This can’t be undone.</strong>
          </p>
          {error ? (
            <p role="alert" className="m-0 text-[13px] font-bold text-[#9a3b26]">
              {error}
            </p>
          ) : null}
        </div>

        <div className="flex justify-end gap-2.5 border-t border-[#ece6de] bg-[#f3f6f0] px-5 py-3.5">
          <button
            ref={cancelButtonRef}
            type="button"
            disabled={isDeleting}
            onClick={handleCancel}
            className={`${buttonClassName} border border-[#ddd5cb] bg-white text-[#2b2826]`}
          >
            Cancel
          </button>
          <button
            type="button"
            disabled={isDeleting}
            onClick={handleConfirm}
            className={`${buttonClassName} border-0 bg-[#9a3b26] text-white`}
          >
            <TrashIcon size={16} />
            {isDeleting ? 'Deleting…' : 'Delete listing'}
          </button>
        </div>
      </div>
    </Modal>
  );
}

function TrashIcon({ size }: { size: number }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      <path d="M4 7h16" />
      <path d="M9 7V4h6v3" />
      <path d="M6 7l1 13h10l1-13" />
    </svg>
  );
}
