'use client';

import Image from 'next/image';
import Link from 'next/link';
import { useEffect, useState } from 'react';
import {
  CartCheckoutSummary,
  CartLineNotice,
  CartPersonalization,
  CartPricingProgress,
  CartQuantityStepper,
} from '@/components/shared/cart-line-parts';
import { LAST_SHOP_DIVISION_KEY } from '@/shop/remember-shop-division';
import { SHOP_DIVISION_SLUGS } from '@/shop/shop-divisions';
import { useCart } from 'lib/cart/cart-context';
import { lineTotalCents } from 'lib/cart/cart-pricing';
import type { CartLine } from 'lib/cart/cart-types';
import { formatPriceCents } from 'lib/helpers/money';

function CartPageLine({
  line,
  onRemove,
}: {
  line: CartLine;
  onRemove: () => void;
}) {
  const href = `/shop/${line.division}/${line.slug}`;

  return (
    <li className="flex flex-col gap-2.5 border-b border-[#e6dccb] py-5">
      <div className="grid grid-cols-1 gap-3.5 min-[860px]:grid-cols-[minmax(0,1.3fr)_minmax(0,1.2fr)_auto_96px] min-[860px]:items-start min-[860px]:gap-6">
        <div className="flex items-start gap-3.5">
          <Link
            href={href}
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
          <Link
            href={href}
            className="text-[15px] leading-[1.3] font-extrabold text-[#1f1b18]"
          >
            {line.title}
          </Link>
        </div>
        <div className="flex flex-col gap-1.5">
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
        </div>
        <div className="flex items-center gap-3.5 min-[860px]:flex-col min-[860px]:items-start">
          <CartQuantityStepper line={line} />
          <button
            type="button"
            onClick={onRemove}
            className="cursor-pointer border-0 bg-transparent p-0 text-xs font-extrabold text-[#6b645d] underline"
          >
            Remove
          </button>
        </div>
        <span className="font-(family-name:--font-dm-serif-display) text-lg min-[860px]:text-right">
          {formatPriceCents(lineTotalCents(line))}
        </span>
      </div>
      <CartLineNotice line={line} />
    </li>
  );
}

export default function CartView() {
  const { isLoaded, lines, removeLine, refreshPricing } = useCart();
  const [continueHref, setContinueHref] = useState('/shop');

  useEffect(() => {
    try {
      const division = sessionStorage.getItem(LAST_SHOP_DIVISION_KEY);
      const known = SHOP_DIVISION_SLUGS.find((slug) => slug === division);
      if (known) setContinueHref(`/shop/${known}`);
    } catch {
      // Storage is unavailable in some private browsing modes.
    }
  }, []);

  useEffect(() => {
    if (isLoaded) refreshPricing();
  }, [isLoaded, refreshPricing]);

  return (
    <main className="mx-auto box-border flex max-w-[1080px] flex-col gap-6 px-10 pt-8 pb-18">
      <div className="flex flex-wrap items-baseline justify-between gap-3">
        <h1 className="m-0 font-(family-name:--font-dm-serif-display) text-[44px] leading-none font-normal">
          Your cart
        </h1>
        <Link
          href={continueHref}
          className="text-[13px] font-extrabold tracking-[1.2px] text-[#1f1b18] uppercase"
        >
          Continue shopping ←
        </Link>
      </div>

      {!isLoaded ? null : lines.length === 0 ? (
        <div className="flex flex-col items-start gap-3 py-10">
          <p className="m-0 text-base font-bold text-[#4a433d]">
            Your cart is empty.
          </p>
          <Link
            href="/shop"
            className="text-sm font-extrabold tracking-[1.2px] text-[#1f1b18] uppercase"
          >
            Browse the shop
          </Link>
        </div>
      ) : (
        <div className="grid grid-cols-1 items-start gap-8 min-[860px]:grid-cols-[minmax(0,1fr)_320px]">
          <div className="flex flex-col">
            <CartPricingProgress />
            <ul className="m-0 list-none border-t border-[#ddd2c1] p-0">
              {lines.map((line) => (
                <CartPageLine
                  key={line.lineId}
                  line={line}
                  onRemove={() => removeLine(line.lineId)}
                />
              ))}
            </ul>
          </div>
          <div className="rounded-xl bg-[#fbf6ec] p-5.5 shadow-[inset_0_0_0_1px_#e6dccb]">
            <CartCheckoutSummary />
          </div>
        </div>
      )}
    </main>
  );
}
