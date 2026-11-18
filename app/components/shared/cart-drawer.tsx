'use client';

import Image from 'next/image';
import Link from 'next/link';
import { useEffect, useId, useRef, useState } from 'react';
import { lineTotalCents } from 'lib/cart/cart-pricing';
import { useCart } from 'lib/cart/cart-context';
import type { CartLine } from 'lib/cart/cart-types';
import { formatPriceCents } from 'lib/helpers/money';

const PERSONALIZATION_PREVIEW_LINES = 2;
const PERSONALIZATION_PREVIEW_CHARS = 90;

type CartDrawerLineProps = {
  line: CartLine;
  maxQty: number;
  onQuantityChange: (quantity: number) => void;
  onRemove: () => void;
  onNavigate: () => void;
};

function CartDrawerLine({
  line,
  maxQty,
  onQuantityChange,
  onRemove,
  onNavigate,
}: CartDrawerLineProps) {
  const [showAllPersonalization, setShowAllPersonalization] = useState(false);
  const href = `/shop/${line.division}/${line.slug}`;
  const personalization = line.personalization;
  const personalizationIsLong =
    personalization !== null &&
    (personalization.split('\n').length > PERSONALIZATION_PREVIEW_LINES ||
      personalization.length > PERSONALIZATION_PREVIEW_CHARS);

  return (
    <li className="flex gap-3.5 border-b border-[#e6dccb] py-4">
      <Link
        href={href}
        onClick={onNavigate}
        tabIndex={-1}
        aria-hidden="true"
        className="relative block size-18 flex-none overflow-hidden rounded-lg bg-[#e6dccb]"
      >
        {line.coverUrl ? (
          <Image
            src={line.coverUrl}
            alt=""
            fill
            unoptimized
            sizes="72px"
            className="object-cover"
          />
        ) : null}
      </Link>
      <div className="flex min-w-0 flex-1 flex-col gap-1.5">
        <div className="flex items-start justify-between gap-3">
          <Link
            href={href}
            onClick={onNavigate}
            className="text-[15px] leading-[1.3] font-extrabold text-[#1f1b18]"
          >
            {line.title}
          </Link>
          <span className="flex-none font-(family-name:--font-dm-serif-display) text-lg">
            {formatPriceCents(lineTotalCents(line))}
          </span>
        </div>
        {line.optionLabels.length > 0 ? (
          <ul className="m-0 flex list-none flex-col p-0 text-xs text-[#6b645d]">
            {line.optionLabels.map((label) => (
              <li key={label}>{label}</li>
            ))}
          </ul>
        ) : null}
        {personalization ? (
          <div className="flex flex-col gap-0.5 text-xs text-[#3a2f28]">
            <span className="text-[10px] font-extrabold tracking-[1.2px] text-[#6b645d] uppercase">
              Personalized
            </span>
            <p
              className={`m-0 whitespace-pre-line ${showAllPersonalization ? '' : 'line-clamp-2'}`}
            >
              {personalization}
            </p>
            {personalizationIsLong ? (
              <button
                type="button"
                onClick={() => setShowAllPersonalization((shown) => !shown)}
                className="cursor-pointer self-start border-0 bg-transparent p-0 text-xs font-extrabold text-[#1f1b18] underline"
              >
                {showAllPersonalization ? 'Show less' : 'Show all'}
              </button>
            ) : null}
          </div>
        ) : null}
        <div className="mt-1 flex items-center gap-3.5">
          <div
            role="group"
            aria-label="Quantity"
            className="flex h-9 items-center rounded-lg border border-[#cfc3b1] bg-[#fffdf8]"
          >
            <button
              type="button"
              aria-label="Decrease quantity"
              disabled={line.quantity <= 1}
              onClick={() => onQuantityChange(line.quantity - 1)}
              className="h-full w-8.5 cursor-pointer border-0 bg-transparent text-base font-extrabold text-[#1f1b18] disabled:cursor-not-allowed disabled:opacity-40"
            >
              −
            </button>
            <span className="min-w-6 text-center text-sm font-black">
              {line.quantity}
            </span>
            <button
              type="button"
              aria-label="Increase quantity"
              disabled={line.quantity >= maxQty}
              onClick={() => onQuantityChange(line.quantity + 1)}
              className="h-full w-8.5 cursor-pointer border-0 bg-transparent text-base font-extrabold text-[#1f1b18] disabled:cursor-not-allowed disabled:opacity-40"
            >
              +
            </button>
          </div>
          <button
            type="button"
            onClick={onRemove}
            className="cursor-pointer border-0 bg-transparent p-0 text-xs font-extrabold text-[#6b645d] underline"
          >
            Remove
          </button>
        </div>
      </div>
    </li>
  );
}

export default function CartDrawer() {
  const {
    lines,
    itemCount,
    subtotalCents,
    drawerOpen,
    closeDrawer,
    updateQuantity,
    removeLine,
    maxQtyFor,
  } = useCart();
  const dialogRef = useRef<HTMLDialogElement>(null);
  const headingId = useId();

  useEffect(() => {
    const dialog = dialogRef.current;
    if (!dialog) return;
    if (drawerOpen && !dialog.open) dialog.showModal();
    if (!drawerOpen && dialog.open) dialog.close();
  }, [drawerOpen]);

  return (
    <dialog
      ref={dialogRef}
      aria-labelledby={headingId}
      onClose={closeDrawer}
      onClick={(event) => {
        if (event.target === event.currentTarget) closeDrawer();
      }}
      className="fixed inset-y-0 right-0 left-auto m-0 h-dvh max-h-none w-[420px] max-w-full border-0 bg-[#f5eee2] p-0 font-(family-name:--font-nunito) text-[#1f1b18] shadow-[-12px_0_32px_rgba(31,27,24,.18)] backdrop:bg-[rgba(31,27,24,.45)] open:motion-safe:animate-cart-drawer-in max-[479px]:w-full"
    >
      <div className="flex h-full flex-col">
        <div className="flex items-center justify-between gap-3 border-b border-[#ddd2c1] px-6 py-4.5">
          <h2
            id={headingId}
            className="m-0 flex items-baseline gap-2 font-(family-name:--font-dm-serif-display) text-[28px] font-normal"
          >
            Your cart
            <span className="font-(family-name:--font-nunito) text-sm font-bold text-[#6b645d]">
              ({itemCount} {itemCount === 1 ? 'item' : 'items'})
            </span>
          </h2>
          <button
            type="button"
            aria-label="Close cart"
            onClick={closeDrawer}
            className="flex size-11 cursor-pointer items-center justify-center rounded-full border-0 bg-transparent text-[28px] leading-none text-[#1f1b18]"
          >
            ×
          </button>
        </div>

        {lines.length === 0 ? (
          <div className="flex flex-1 flex-col items-center justify-center gap-3 px-6 text-center">
            <p className="m-0 text-base font-bold text-[#4a433d]">
              Your cart is empty.
            </p>
            <Link
              href="/shop"
              onClick={closeDrawer}
              className="text-sm font-extrabold tracking-[1.2px] text-[#1f1b18] uppercase"
            >
              Browse the shop
            </Link>
          </div>
        ) : (
          <>
            <ul className="m-0 flex-1 list-none overflow-y-auto px-6 py-0">
              {lines.map((line) => (
                <CartDrawerLine
                  key={line.lineId}
                  line={line}
                  maxQty={maxQtyFor(line.lineId)}
                  onQuantityChange={(quantity) =>
                    updateQuantity(line.lineId, quantity)
                  }
                  onRemove={() => removeLine(line.lineId)}
                  onNavigate={closeDrawer}
                />
              ))}
            </ul>
            <div className="flex flex-col gap-3 border-t border-[#ddd2c1] bg-[#fbf6ec] px-6 pt-4.5 pb-6">
              <div className="flex items-baseline justify-between">
                <span className="text-sm font-extrabold">Subtotal</span>
                <span className="font-(family-name:--font-dm-serif-display) text-2xl">
                  {formatPriceCents(subtotalCents)}
                </span>
              </div>
              <p className="m-0 text-xs text-[#6b645d]">
                Shipping and taxes calculated at checkout
              </p>
              <button
                type="button"
                className="h-14 w-full cursor-pointer rounded-[10px] border-0 bg-[#24493b] text-[15px] font-black tracking-[1.6px] text-[#f5eee2] uppercase shadow-[0_4px_0_#17302a]"
              >
                Checkout
              </button>
              <Link
                href="/cart"
                onClick={closeDrawer}
                className="text-center text-[13px] font-extrabold tracking-[1.2px] text-[#1f1b18] uppercase"
              >
                View cart
              </Link>
            </div>
          </>
        )}
      </div>
    </dialog>
  );
}
