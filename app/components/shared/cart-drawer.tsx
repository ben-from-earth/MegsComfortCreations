'use client';

import Image from 'next/image';
import Link from 'next/link';
import { useEffect, useId, useRef } from 'react';
import {
  CartCheckoutSummary,
  CartLineNotice,
  CartPersonalization,
  CartPricingProgress,
  CartQuantityStepper,
} from '@/components/shared/cart-line-parts';
import { lineTotalCents } from 'lib/cart/cart-pricing';
import { useCart } from 'lib/cart/cart-context';
import type { CartLine } from 'lib/cart/cart-types';
import { formatPriceCents } from 'lib/helpers/money';

type CartDrawerLineProps = {
  line: CartLine;
  onRemove: () => void;
  onNavigate: () => void;
};

function CartDrawerLine({ line, onRemove, onNavigate }: CartDrawerLineProps) {
  const href = `/shop/${line.division}/${line.slug}`;

  return (
    <li className="flex flex-col gap-2 border-b border-[#e6dccb] py-4">
      <div className="flex gap-3.5">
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
          {line.personalization ? (
            <CartPersonalization text={line.personalization} />
          ) : null}
          <div className="mt-1 flex items-center gap-3.5">
            <CartQuantityStepper line={line} />
            <button
              type="button"
              onClick={onRemove}
              className="cursor-pointer border-0 bg-transparent p-0 text-xs font-extrabold text-[#6b645d] underline"
            >
              Remove
            </button>
          </div>
        </div>
      </div>
      <CartLineNotice line={line} onNavigate={onNavigate} />
    </li>
  );
}

export default function CartDrawer() {
  const { lines, itemCount, drawerOpen, closeDrawer, removeLine } = useCart();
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
        <CartPricingProgress />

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
                  onRemove={() => removeLine(line.lineId)}
                  onNavigate={closeDrawer}
                />
              ))}
            </ul>
            <div className="border-t border-[#ddd2c1] bg-[#fbf6ec] px-6 pt-4.5 pb-6">
              <CartCheckoutSummary>
                <Link
                  href="/cart"
                  onClick={closeDrawer}
                  className="text-center text-[13px] font-extrabold tracking-[1.2px] text-[#1f1b18] uppercase"
                >
                  View cart
                </Link>
              </CartCheckoutSummary>
            </div>
          </>
        )}
      </div>
    </dialog>
  );
}
