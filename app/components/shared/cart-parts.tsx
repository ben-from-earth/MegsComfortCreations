'use client';

import Image from 'next/image';
import Link from 'next/link';
import { useId, useState, type ReactNode } from 'react';
import Modal from '@/components/ui/modal';
import { useCart } from 'lib/cart/cart-context';
import { cartLineNotice } from 'lib/cart/cart-notices';
import { startCheckout } from 'lib/cart/checkout';
import type { CartLine } from 'lib/cart/cart-types';
import { formatPriceCents } from 'lib/helpers/money';

const PERSONALIZATION_PREVIEW_LINES = 2;
const PERSONALIZATION_PREVIEW_CHARS = 90;

export function CartLineNotice({
  line,
  onNavigate,
}: {
  line: CartLine;
  onNavigate?: () => void;
}) {
  const { priceLineFor } = useCart();
  const priceLine = priceLineFor(line.lineId);
  if (!priceLine) return null;
  const notice = cartLineNotice(priceLine);
  if (!notice) return null;

  const toneClassName =
    notice.tone === 'amber'
      ? 'bg-[#fffaf0] text-[#8a5a22]'
      : 'bg-[#fbefea] text-[#9a3b26]';

  return (
    <p
      className={`m-0 rounded-md px-2.5 py-1.5 text-xs font-extrabold ${toneClassName}`}
    >
      {priceLine.status === 'options_changed' ? (
        <Link
          href={`/shop/${line.division}/${line.slug}`}
          onClick={onNavigate}
          className="text-inherit"
        >
          {notice.text}
        </Link>
      ) : (
        notice.text
      )}
    </p>
  );
}

export function CartLineCover({
  line,
  onNavigate,
}: {
  line: CartLine;
  onNavigate?: () => void;
}) {
  return (
    <Link
      href={`/shop/${line.division}/${line.slug}`}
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
  );
}

export function CartOptionLabels({ labels }: { labels: string[] }) {
  if (labels.length === 0) return null;
  return (
    <ul className="m-0 flex list-none flex-col p-0 text-xs text-[#6b645d]">
      {labels.map((label) => (
        <li key={label}>{label}</li>
      ))}
    </ul>
  );
}

export function CartPersonalization({ text }: { text: string }) {
  const [showAll, setShowAll] = useState(false);
  const isLong =
    text.split('\n').length > PERSONALIZATION_PREVIEW_LINES ||
    text.length > PERSONALIZATION_PREVIEW_CHARS;

  return (
    <div className="flex flex-col gap-0.5 text-xs text-[#3a2f28]">
      <span className="text-[10px] font-extrabold tracking-[1.2px] text-[#6b645d] uppercase">
        Personalized
      </span>
      <p className={`m-0 whitespace-pre-line ${showAll ? '' : 'line-clamp-2'}`}>
        {text}
      </p>
      {isLong ? (
        <button
          type="button"
          onClick={() => setShowAll((shown) => !shown)}
          className="cursor-pointer self-start border-0 bg-transparent p-0 text-xs font-extrabold text-[#1f1b18] underline"
        >
          {showAll ? 'Show less' : 'Show all'}
        </button>
      ) : null}
    </div>
  );
}

export function CartQuantityStepper({ line }: { line: CartLine }) {
  const { updateQuantity, maxQtyFor } = useCart();
  const maxQty = maxQtyFor(line.lineId);

  return (
    <div
      role="group"
      aria-label="Quantity"
      className="flex h-9 w-fit items-center rounded-lg border border-[#cfc3b1] bg-[#fffdf8]"
    >
      <button
        type="button"
        aria-label="Decrease quantity"
        disabled={line.quantity <= 1}
        onClick={() => updateQuantity(line.lineId, line.quantity - 1)}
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
        onClick={() => updateQuantity(line.lineId, line.quantity + 1)}
        className="h-full w-8.5 cursor-pointer border-0 bg-transparent text-base font-extrabold text-[#1f1b18] disabled:cursor-not-allowed disabled:opacity-40"
      >
        +
      </button>
    </div>
  );
}

export function CartPricingProgress() {
  const { pricingStatus } = useCart();
  return (
    <div aria-hidden="true" className="h-0.75 overflow-hidden">
      {pricingStatus === 'loading' ? (
        <div className="h-full w-full bg-[#24493b] motion-safe:animate-pulse" />
      ) : null}
    </div>
  );
}

function CheckoutComingSoonModal({ onClose }: { onClose: () => void }) {
  const messageId = useId();

  return (
    <Modal aria-labelledby={messageId} onClose={onClose}>
      <div className="flex w-[min(400px,100%)] flex-col gap-4 rounded-xl bg-[#f5eee2] p-6 font-(family-name:--font-nunito) text-[#1f1b18] shadow-[0_12px_28px_rgba(31,27,24,.25)]">
        <p
          id={messageId}
          className="m-0 text-base leading-normal font-bold"
        >
          Checkout is coming soon. Your cart is saved on this device.
        </p>
        <button
          type="button"
          onClick={onClose}
          className="h-11 cursor-pointer self-end rounded-[10px] border-0 bg-[#24493b] px-5 text-sm font-black tracking-[1.2px] text-[#f5eee2] uppercase"
        >
          OK
        </button>
      </div>
    </Modal>
  );
}

export function CartCheckoutSummary({ children }: { children?: ReactNode }) {
  const { subtotalCents, hasBlockedLines } = useCart();
  const [showComingSoon, setShowComingSoon] = useState(false);

  return (
    <div className="flex flex-col gap-3">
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
        disabled={hasBlockedLines}
        onClick={() => {
          if (startCheckout() === 'coming_soon') setShowComingSoon(true);
        }}
        className="h-14 w-full cursor-pointer rounded-[10px] border-0 bg-[#24493b] text-[15px] font-black tracking-[1.6px] text-[#f5eee2] uppercase shadow-[0_4px_0_#17302a] disabled:cursor-not-allowed disabled:opacity-60"
      >
        Checkout
      </button>
      {hasBlockedLines ? (
        <p className="m-0 text-center text-xs font-extrabold text-[#9a3b26]">
          Remove unavailable items to check out
        </p>
      ) : null}
      {children}
      {showComingSoon ? (
        <CheckoutComingSoonModal onClose={() => setShowComingSoon(false)} />
      ) : null}
    </div>
  );
}
