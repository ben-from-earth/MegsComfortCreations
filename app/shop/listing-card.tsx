import Image from 'next/image';
import Link from 'next/link';
import { formatPriceCents } from 'lib/helpers/money';
import type { ShopListingCard } from 'lib/shop/shop-queries';

function badgeClassName(badge: string) {
  if (badge === 'New') return 'bg-[#ec7a85] text-[#1f1b18]';
  if (badge === 'Personalized') return 'bg-[#24493b] text-[#f5eee2]';
  return 'bg-[#c4452a] text-white';
}

function cardMeta(card: ShopListingCard) {
  if (card.soldOut) return 'Back soon';
  if (card.inventoryMode === 'made_to_order') {
    return card.processingTime
      ? `Made to order · ${card.processingTime}`
      : 'Made to order';
  }
  return card.processingTime;
}

export default function ListingCard({ card }: { card: ShopListingCard }) {
  const meta = cardMeta(card);

  return (
    <Link
      href={`/shop/${card.division}/${card.slug}`}
      className="group flex flex-col gap-3 text-[#1f1b18] no-underline focus-visible:rounded-[10px] focus-visible:outline-3 focus-visible:outline-offset-4 focus-visible:outline-[#1f1b18]"
    >
      <span className="relative block aspect-[4/5] overflow-hidden rounded-[10px] bg-[#e6dccb] shadow-[0_6px_16px_rgba(60,40,25,.14)] group-hover:shadow-[0_14px_28px_rgba(60,40,25,.22)] group-focus-visible:shadow-[0_14px_28px_rgba(60,40,25,.22)] motion-safe:transition-[translate,box-shadow] motion-safe:duration-150 motion-safe:group-hover:-translate-y-0.75 motion-safe:group-focus-visible:-translate-y-0.75">
        {card.coverUrl ? (
          <Image
            src={card.coverUrl}
            alt={card.coverAlt || card.title}
            fill
            unoptimized
            sizes="(min-width: 1320px) 300px, (min-width: 640px) 45vw, 90vw"
            className={`object-cover ${card.soldOut ? 'grayscale-60' : ''}`}
          />
        ) : null}
        {card.badge ? (
          <span
            className={`absolute top-2.5 left-2.5 inline-flex h-6 items-center rounded-full px-2.5 text-[11px] font-black tracking-[0.4px] shadow-[0_1px_3px_rgba(0,0,0,.2)] ${badgeClassName(card.badge)}`}
          >
            {card.badge}
          </span>
        ) : null}
        {card.soldOut ? (
          <span className="absolute inset-0 flex items-center justify-center bg-[rgba(245,238,226,.55)]">
            <span className="rounded-full bg-[#1f1b18] px-3.5 py-1.5 text-xs font-black tracking-[1.6px] text-[#f5eee2] uppercase">
              Sold out
            </span>
          </span>
        ) : null}
      </span>
      <span className="flex flex-col gap-1 px-0.5">
        <span className="text-base leading-[1.3] font-extrabold">
          {card.title}
        </span>
        <span className="flex items-baseline gap-1.5">
          {card.hasPriceOptions ? (
            <span className="text-xs font-bold text-[#6b645d]">From</span>
          ) : null}
          <span className="font-(family-name:--font-dm-serif-display) text-[22px]">
            {formatPriceCents(card.minPriceCents)}
          </span>
        </span>
        {meta ? (
          <span className="text-xs font-bold text-[#6b645d]">{meta}</span>
        ) : null}
      </span>
    </Link>
  );
}
