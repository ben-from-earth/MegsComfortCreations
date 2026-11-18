'use client';

import { useId, useRef, useState, type ReactNode } from 'react';
import { useCart } from 'lib/cart/cart-context';
import { unitPriceCents } from 'lib/cart/cart-pricing';
import {
  LISTING_SHIPPING_SIZE_HELP,
  LISTING_SHIPPING_SIZE_LABELS,
} from 'lib/constants/listings';
import { formatPriceCents } from 'lib/helpers/money';
import type {
  ShopListing,
  ShopListingOptionGroup,
  ShopListingOptionValue,
} from 'lib/shop/shop-queries';
import { SHOP_PACKAGING_LINE } from '@/shop/shop-divisions';

const SWATCH_COLORS = [
  ['red', '#8a1f24'],
  ['green', '#24493b'],
  ['gold', '#b8913f'],
  ['silver', '#b8b8b8'],
  ['black', '#1f1b18'],
  ['white', '#f5eee2'],
  ['pink', '#ec7a85'],
  ['blue', '#3e4a6b'],
] as const;

const COLOR_GROUP_PATTERN = /colou?r/i;
const SIZE_GROUP_PATTERN = /size/i;
const BOOK_LIMIT_PATTERN = /up to (\d+)/i;
const HELP_SEPARATOR = ' · ';

type ListingBuyBoxProps = {
  listing: ShopListing;
  divisionLabel: string;
  care: string;
};

function splitValueName(name: string) {
  const separatorIndex = name.indexOf(HELP_SEPARATOR);
  if (separatorIndex === -1) return { label: name, help: '' };
  return {
    label: name.slice(0, separatorIndex),
    help: name.slice(separatorIndex + HELP_SEPARATOR.length),
  };
}

function swatchColor(name: string) {
  const lowerName = name.toLowerCase();
  return SWATCH_COLORS.find(([word]) => lowerName.includes(word))?.[1] ?? null;
}

function deltaText(priceDeltaCents: number) {
  return priceDeltaCents > 0
    ? `+${formatPriceCents(priceDeltaCents)}`
    : 'Included';
}

type OptionGroupProps = {
  group: ShopListingOptionGroup;
  selected: ShopListingOptionValue;
  disabled: boolean;
  onSelect: (valueId: string) => void;
};

function OptionGroupFieldset({
  group,
  selected,
  disabled,
  onSelect,
}: OptionGroupProps) {
  const isColorGroup = COLOR_GROUP_PATTERN.test(group.name);
  const selectedLabel = splitValueName(selected.name).label;

  return (
    <fieldset disabled={disabled} className="m-0 border-0 p-0">
      <legend className="pb-2.5 text-sm font-black">
        {group.name}:{' '}
        <span className="font-bold">
          {selectedLabel}
          {selected.priceDeltaCents > 0
            ? ` (${deltaText(selected.priceDeltaCents)})`
            : ''}
        </span>
      </legend>
      {isColorGroup ? (
        <div className="flex flex-wrap gap-3">
          {group.values.map((value) => {
            const color = swatchColor(value.name);
            return (
              <label
                key={value.id}
                className="relative flex size-11 cursor-pointer items-center justify-center rounded-full text-base font-black text-[#1f1b18] shadow-[inset_0_0_0_1px_rgba(0,0,0,.15)] has-checked:shadow-[0_0_0_3px_#f5eee2,0_0_0_5px_#1f1b18] has-focus-visible:outline-3 has-focus-visible:outline-offset-6 has-focus-visible:outline-[#1f1b18] has-disabled:cursor-not-allowed has-disabled:opacity-60"
                style={{ backgroundColor: color ?? '#e6dccb' }}
              >
                <input
                  type="radio"
                  name={`option-${group.id}`}
                  aria-label={
                    value.priceDeltaCents > 0
                      ? `${value.name}, adds ${formatPriceCents(value.priceDeltaCents)}`
                      : value.name
                  }
                  checked={value.id === selected.id}
                  onChange={() => onSelect(value.id)}
                  className="sr-only"
                />
                {color ? null : (
                  <span aria-hidden="true">
                    {value.name.charAt(0).toUpperCase()}
                  </span>
                )}
              </label>
            );
          })}
        </div>
      ) : (
        <div className="grid grid-cols-3 gap-2.5">
          {group.values.map((value) => {
            const { label, help } = splitValueName(value.name);
            return (
              <label
                key={value.id}
                className="flex cursor-pointer flex-col items-start gap-0.75 rounded-xl border border-[#d8ccb9] bg-[#fbf6ec] px-3.5 py-3 text-[#1f1b18] has-checked:border-[#1f1b18] has-checked:bg-[#fffdf8] has-checked:shadow-[0_0_0_1px_#1f1b18] has-focus-visible:outline-3 has-focus-visible:outline-offset-2 has-focus-visible:outline-[#1f1b18] has-disabled:cursor-not-allowed has-disabled:opacity-60"
              >
                <input
                  type="radio"
                  name={`option-${group.id}`}
                  checked={value.id === selected.id}
                  onChange={() => onSelect(value.id)}
                  className="sr-only"
                />
                <span className="text-[15px] font-black">{label}</span>
                {help ? (
                  <span className="text-xs font-bold text-[#5b5047]">
                    {help}
                  </span>
                ) : null}
                <span className="text-xs font-extrabold text-[#24493b]">
                  {deltaText(value.priceDeltaCents)}
                </span>
              </label>
            );
          })}
        </div>
      )}
    </fieldset>
  );
}

function InfoIcon({ children }: { children: ReactNode }) {
  return (
    <svg
      width="18"
      height="18"
      viewBox="0 0 24 24"
      fill="none"
      stroke="#24493b"
      strokeWidth="2"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
      className="shrink-0"
    >
      {children}
    </svg>
  );
}

function Accordion({
  title,
  defaultOpen = false,
  children,
}: {
  title: string;
  defaultOpen?: boolean;
  children: ReactNode;
}) {
  return (
    <details open={defaultOpen} className="group border-b border-[#ddd2c1]">
      <summary className="flex h-14 cursor-pointer list-none items-center justify-between px-1 text-[15px] font-black text-[#1f1b18] [&::-webkit-details-marker]:hidden">
        {title}
        <span aria-hidden="true" className="text-xl font-bold">
          <span className="group-open:hidden">+</span>
          <span className="hidden group-open:inline">−</span>
        </span>
      </summary>
      <div className="mx-1 mb-4.5 flex flex-col gap-2 text-sm leading-[1.6] text-[#3a2f28]">
        {children}
      </div>
    </details>
  );
}

export default function ListingBuyBox({
  listing,
  divisionLabel,
  care,
}: ListingBuyBoxProps) {
  const groups = listing.optionGroups.filter(
    (group) => group.values.length > 0,
  );
  const [selectedByGroup, setSelectedByGroup] = useState<
    Record<string, string>
  >(() =>
    Object.fromEntries(
      groups.flatMap((group) => {
        const first = group.values[0];
        return first ? [[group.id, first.id]] : [];
      }),
    ),
  );
  const [quantity, setQuantity] = useState(1);
  const [personalization, setPersonalization] = useState('');
  const [showPersonalizationError, setShowPersonalizationError] =
    useState(false);
  const textareaRef = useRef<HTMLTextAreaElement>(null);
  const fieldId = useId();
  const { addLine, openDrawer, announce } = useCart();

  const selectedValues = groups.map((group) => ({
    group,
    value:
      group.values.find((value) => value.id === selectedByGroup[group.id]) ??
      group.values[0],
  }));
  const unitCents = unitPriceCents(
    listing.basePriceCents,
    selectedValues.map(({ value }) => value?.priceDeltaCents ?? 0),
  );
  const hasPriceOptions = groups.some((group) =>
    group.values.some((value) => value.priceDeltaCents > 0),
  );

  const isCustomOrnament = listing.division === 'custom-ornaments';
  const trimmedLength = personalization.trim().length;
  const charLimit = listing.personalizationCharLimit;
  const overCharLimit = charLimit !== null && trimmedLength > charLimit;
  const personalizationMissing =
    listing.personalizationEnabled &&
    listing.personalizationRequired &&
    trimmedLength === 0;
  const personalizationBlocked =
    listing.personalizationEnabled && (personalizationMissing || overCharLimit);

  const selectedSizeName = selectedValues.find(({ group }) =>
    SIZE_GROUP_PATTERN.test(group.name),
  )?.value?.name;
  const bookLimitMatch =
    isCustomOrnament && selectedSizeName
      ? BOOK_LIMIT_PATTERN.exec(selectedSizeName)
      : null;
  const bookLimit = bookLimitMatch ? Number(bookLimitMatch[1]) : null;
  const bookLines = personalization
    .split('\n')
    .filter((line) => line.trim().length > 0).length;
  const overBookLimit = bookLimit !== null && bookLines > bookLimit;

  const maxQty = listing.maxQty;
  const atQuantityCap = quantity >= maxQty;
  const helpId = `${fieldId}-help`;
  const errorId = `${fieldId}-error`;
  const showError = showPersonalizationError && personalizationMissing;

  function handleAddToCart() {
    if (personalizationMissing) {
      setShowPersonalizationError(true);
      textareaRef.current?.focus();
      return;
    }
    if (personalizationBlocked) {
      textareaRef.current?.focus();
      return;
    }

    const trimmedPersonalization = personalization.trim();
    addLine(
      {
        listingId: listing.id,
        slug: listing.slug,
        division: listing.division,
        title: listing.title,
        coverUrl: listing.images[0]?.url ?? null,
        optionValueIds: selectedValues.flatMap(({ value }) =>
          value ? [value.id] : [],
        ),
        optionLabels: selectedValues.flatMap(({ group, value }) =>
          value ? [`${group.name}: ${splitValueName(value.name).label}`] : [],
        ),
        personalization:
          listing.personalizationEnabled && trimmedPersonalization
            ? trimmedPersonalization
            : null,
        quantity,
        unitPriceCents: unitCents,
      },
      maxQty,
    );
    openDrawer();
    announce('Added to cart');
  }

  return (
    <div className="flex flex-col gap-5.5">
      <div>
        <p className="m-0 text-[13px] font-extrabold tracking-[2.4px] text-[#c4452a] uppercase">
          {divisionLabel}
        </p>
        <h1 className="mt-2 mb-0 font-(family-name:--font-dm-serif-display) text-[44px] leading-[1.05] font-normal tracking-[-0.5px]">
          {listing.title}
        </h1>
        <p className="mt-3.5 mb-0 flex flex-wrap items-baseline gap-2.5">
          <span className="font-(family-name:--font-dm-serif-display) text-[36px]">
            {formatPriceCents(unitCents * quantity)}
          </span>
          {quantity > 1 ? (
            <span className="text-[13px] font-bold text-[#6b645d]">
              {quantity} × {formatPriceCents(unitCents)}
            </span>
          ) : hasPriceOptions ? (
            <span className="text-[13px] font-bold text-[#6b645d]">
              Price updates with your choices
            </span>
          ) : null}
        </p>
      </div>

      {selectedValues.map(({ group, value }) =>
        value ? (
          <OptionGroupFieldset
            key={group.id}
            group={group}
            selected={value}
            disabled={listing.soldOut}
            onSelect={(valueId) =>
              setSelectedByGroup((current) => ({
                ...current,
                [group.id]: valueId,
              }))
            }
          />
        ) : null,
      )}

      {listing.personalizationEnabled ? (
        <div className="flex flex-col gap-2">
          <label htmlFor={fieldId} className="text-sm font-black">
            {isCustomOrnament ? 'Your books' : 'Your personalization'}
            {listing.personalizationRequired ? (
              <span className="font-bold text-[#c4452a]"> *</span>
            ) : null}
          </label>
          {listing.personalizationInstructions ? (
            <span
              id={helpId}
              className="text-[13px] leading-normal whitespace-pre-line text-[#4a433d]"
            >
              {listing.personalizationInstructions}
            </span>
          ) : null}
          <textarea
            ref={textareaRef}
            id={fieldId}
            rows={5}
            value={personalization}
            onChange={(event) => setPersonalization(event.target.value)}
            aria-describedby={
              [
                listing.personalizationInstructions ? helpId : null,
                showError ? errorId : null,
              ]
                .filter(Boolean)
                .join(' ') || undefined
            }
            aria-invalid={showError || overCharLimit || undefined}
            className="box-border resize-y rounded-[10px] border border-[#cfc3b1] bg-[#fffdf8] p-3 text-[15px] leading-normal text-[#1f1b18]"
          />
          <div className="flex flex-wrap items-start justify-between gap-3">
            {showError ? (
              <span
                id={errorId}
                className="text-[13px] font-extrabold text-[#9a3b26]"
              >
                Add your personalization to continue
              </span>
            ) : (
              <span />
            )}
            <span className="flex gap-3 text-xs font-extrabold">
              {bookLimit !== null ? (
                <span
                  className={overBookLimit ? 'text-[#9a3b26]' : 'text-[#6b645d]'}
                >
                  {bookLines} of {bookLimit} books
                </span>
              ) : null}
              {charLimit !== null ? (
                <span
                  className={
                    overCharLimit
                      ? 'font-extrabold text-[#9a3b26]'
                      : 'font-bold text-[#6b645d]'
                  }
                >
                  {trimmedLength} / {charLimit}
                </span>
              ) : null}
            </span>
          </div>
        </div>
      ) : null}

      <div className="flex flex-col gap-2">
        <div className="flex flex-wrap items-stretch gap-3">
          <div className="flex flex-col items-center gap-1">
            <div
              role="group"
              aria-label="Quantity"
              className="flex h-14 items-center rounded-[10px] border border-[#cfc3b1] bg-[#fffdf8]"
            >
              <button
                type="button"
                aria-label="Decrease quantity"
                disabled={listing.soldOut || quantity <= 1}
                onClick={() => setQuantity((current) => Math.max(1, current - 1))}
                className="h-full w-12 cursor-pointer border-0 bg-transparent text-xl font-extrabold text-[#1f1b18] disabled:cursor-not-allowed disabled:opacity-40"
              >
                −
              </button>
              <span
                aria-live="polite"
                className="min-w-7 text-center text-base font-black"
              >
                {quantity}
              </span>
              <button
                type="button"
                aria-label="Increase quantity"
                disabled={listing.soldOut || atQuantityCap}
                onClick={() =>
                  setQuantity((current) => Math.min(maxQty, current + 1))
                }
                className="h-full w-12 cursor-pointer border-0 bg-transparent text-xl font-extrabold text-[#1f1b18] disabled:cursor-not-allowed disabled:opacity-40"
              >
                +
              </button>
            </div>
            {!listing.soldOut && atQuantityCap ? (
              <span className="text-xs font-extrabold text-[#6b645d]">
                Max {maxQty}
              </span>
            ) : null}
          </div>
          <button
            type="button"
            disabled={listing.soldOut}
            aria-disabled={personalizationBlocked || undefined}
            onClick={handleAddToCart}
            className="inline-flex h-14 flex-[1_1_220px] cursor-pointer items-center justify-center gap-2.5 rounded-[10px] border-0 bg-[#24493b] text-[15px] font-black tracking-[1.6px] text-[#f5eee2] uppercase shadow-[0_4px_0_#17302a] disabled:cursor-not-allowed disabled:opacity-60 aria-disabled:cursor-not-allowed aria-disabled:opacity-60"
          >
            {listing.soldOut ? 'Sold out' : 'Add to cart'}
          </button>
        </div>
        {listing.soldOut ? (
          <p className="m-0 text-[13px] font-bold text-[#6b645d]">
            Back soon. Check again later.
          </p>
        ) : null}
      </div>

      <ul className="m-0 flex list-none flex-col gap-2.5 rounded-xl bg-[#fbf6ec] px-4.5 py-4 text-sm font-bold shadow-[inset_0_0_0_1px_#e6dccb]">
        <li className="flex items-center gap-2.5">
          <InfoIcon>
            <path d="M14 4l6 6L9 21H3v-6z" />
          </InfoIcon>
          {listing.inventoryMode === 'made_to_order'
            ? 'Made by hand, just for you'
            : 'Ready to ship'}
        </li>
        {listing.processingTime ? (
          <li className="flex items-center gap-2.5">
            <InfoIcon>
              <circle cx="12" cy="12" r="8" />
              <path d="M12 8v4l3 2" />
            </InfoIcon>
            {listing.processingTime}
          </li>
        ) : null}
        <li className="flex items-center gap-2.5">
          <InfoIcon>
            <path d="M3 8l9-5 9 5v8l-9 5-9-5z" />
            <path d="M3 8l9 5 9-5M12 13v8" />
          </InfoIcon>
          {SHOP_PACKAGING_LINE}
        </li>
      </ul>

      <div className="border-t border-[#ddd2c1]">
        <Accordion title="Details" defaultOpen>
          <p className="m-0 whitespace-pre-line">{listing.description}</p>
        </Accordion>
        <Accordion title="Shipping & processing">
          {listing.processingTime ? (
            <p className="m-0">{listing.processingTime}</p>
          ) : null}
          <p className="m-0">
            {LISTING_SHIPPING_SIZE_LABELS[listing.shippingSize]}:{' '}
            {LISTING_SHIPPING_SIZE_HELP[listing.shippingSize]}
          </p>
        </Accordion>
        <Accordion title="Care">
          <p className="m-0">{care}</p>
        </Accordion>
      </div>
    </div>
  );
}
