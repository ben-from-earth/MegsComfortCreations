import type { Metadata } from 'next';
import Image from 'next/image';
import Link from 'next/link';
import { notFound } from 'next/navigation';
import ListingCard from '@/shop/listing-card';
import RememberShopDivision from '@/shop/remember-shop-division';
import { SHOP_DIVISIONS, type ShopDivision } from '@/shop/shop-divisions';
import {
  listDivisionListings,
  SHOP_LISTING_SORTS,
  type ShopListingSort,
} from 'lib/shop/shop-queries';

export const dynamicParams = false;
export const revalidate = 300;

const SORT_LABELS = {
  featured: 'Featured',
  newest: 'Newest',
  price_asc: 'Price ↑',
  price_desc: 'Price ↓',
} as const satisfies Record<ShopListingSort, string>;

type SearchParamValue = string | string[] | undefined;

type ShopDivisionPageProps = {
  params: Promise<{ division: string }>;
  searchParams: Promise<Record<string, SearchParamValue>>;
};

function findDivision(slug: string) {
  return SHOP_DIVISIONS.find((shopDivision) => shopDivision.slug === slug);
}

function toSort(value: SearchParamValue): ShopListingSort {
  return SHOP_LISTING_SORTS.find((sort) => sort === value) ?? 'featured';
}

function divisionHref(
  slug: ShopDivision['slug'],
  sort: ShopListingSort,
  availableOnly: boolean,
) {
  const query = new URLSearchParams();
  if (sort !== 'featured') query.set('sort', sort);
  if (availableOnly) query.set('available', '1');
  const search = query.toString();
  return search ? `/shop/${slug}?${search}` : `/shop/${slug}`;
}

export function generateStaticParams() {
  return SHOP_DIVISIONS.map(({ slug }) => ({ division: slug }));
}

export async function generateMetadata({
  params,
}: ShopDivisionPageProps): Promise<Metadata> {
  const { division } = await params;
  const shopDivision = findDivision(division);
  if (!shopDivision) return {};

  return {
    title: `${shopDivision.label} · Comfort Creations by Meg`,
    description: shopDivision.blurb.slice(0, 155),
  };
}

function DivisionBanner({ shopDivision }: { shopDivision: ShopDivision }) {
  const { banner } = shopDivision;

  return (
    <section
      aria-labelledby="shop-division-heading"
      className="relative overflow-hidden px-10 pt-11 pb-10"
      style={'color' in banner ? { backgroundColor: banner.color } : undefined}
    >
      {'paperSrc' in banner ? (
        <Image
          src={banner.paperSrc}
          alt=""
          fill
          priority
          sizes="100vw"
          className="object-cover"
        />
      ) : null}
      <div className="relative mx-auto flex max-w-[1320px]">
        <div className="max-w-[560px] -rotate-1 bg-[#f6efe3] px-7.5 pt-5.5 pb-6 shadow-[0_8px_20px_rgba(60,30,15,.18)]">
          <nav
            aria-label="Breadcrumb"
            className="text-xs font-extrabold tracking-[1.6px] text-[#6b4a2a] uppercase"
          >
            <Link href="/shop" className="text-[#6b4a2a]">
              Shop
            </Link>{' '}
            <span aria-hidden="true">/</span> {shopDivision.label}
          </nav>
          <h1
            id="shop-division-heading"
            className="mt-1.5 mb-0 font-(family-name:--font-dm-serif-display) text-[60px] leading-none font-normal tracking-[-0.8px]"
          >
            {shopDivision.label}
          </h1>
          <p className="mt-2.5 mb-0 text-[17px] leading-normal text-[#3a2f28]">
            {shopDivision.blurb}
          </p>
        </div>
      </div>
    </section>
  );
}

export default async function ShopDivisionPage({
  params,
  searchParams,
}: ShopDivisionPageProps) {
  const [{ division }, query] = await Promise.all([params, searchParams]);
  const shopDivision = findDivision(division);
  if (!shopDivision) notFound();

  const sort = toSort(query.sort);
  const availableOnly = query.available === '1';
  const { cards, totalCount } = await listDivisionListings(shopDivision.slug, {
    sort,
    availableOnly,
  });

  return (
    <>
      <RememberShopDivision division={shopDivision.slug} />
      <DivisionBanner shopDivision={shopDivision} />
      <main className="mx-auto box-border flex max-w-[1320px] flex-col gap-5.5 px-10 pt-7 pb-16">
        <nav aria-label="Shop categories" className="flex flex-wrap gap-2">
          {SHOP_DIVISIONS.map((pill) => {
            const isCurrent = pill.slug === shopDivision.slug;
            return (
              <Link
                key={pill.slug}
                href={`/shop/${pill.slug}`}
                aria-current={isCurrent ? 'page' : undefined}
                className={`inline-flex h-9.5 items-center rounded-full px-4 text-[13px] font-extrabold no-underline ${
                  isCurrent
                    ? 'bg-[#1f1b18] text-[#f5eee2]'
                    : 'bg-[#fbf6ec] text-[#1f1b18] shadow-[inset_0_0_0_1px_#ddd2c1]'
                }`}
              >
                {pill.label}
              </Link>
            );
          })}
        </nav>

        <div className="flex flex-wrap items-center justify-between gap-3 border-b border-[#ddd2c1] pb-3.5">
          <p className="m-0 text-sm font-bold text-[#4a433d]">
            {cards.length} of {totalCount} {shopDivision.label.toLowerCase()}
          </p>
          <div className="flex flex-wrap items-center gap-2.5">
            <Link
              href={divisionHref(shopDivision.slug, sort, !availableOnly)}
              scroll={false}
              role="checkbox"
              aria-checked={availableOnly}
              className="inline-flex h-10 items-center gap-2 rounded-[10px] border border-[#ddd2c1] bg-[#fbf6ec] px-3.5 text-[13px] font-extrabold text-[#1f1b18] no-underline"
            >
              <span
                aria-hidden="true"
                className={`box-border inline-flex size-4.5 items-center justify-center rounded-[5px] border-[1.5px] ${
                  availableOnly
                    ? 'border-[#1f1b18] bg-[#1f1b18]'
                    : 'border-[#8a7f72] bg-white'
                }`}
              >
                {availableOnly ? (
                  <svg
                    width="12"
                    height="12"
                    viewBox="0 0 24 24"
                    fill="none"
                    stroke="#f5eee2"
                    strokeWidth="3.4"
                    strokeLinecap="round"
                    strokeLinejoin="round"
                  >
                    <path d="M5 12l5 5L20 7" />
                  </svg>
                ) : null}
              </span>
              Available now
            </Link>
            <div
              role="group"
              aria-label="Sort"
              className="flex gap-1 rounded-xl bg-[#ebe2d3] p-1"
            >
              {SHOP_LISTING_SORTS.map((option) => {
                const isCurrent = option === sort;
                return (
                  <Link
                    key={option}
                    href={divisionHref(
                      shopDivision.slug,
                      option,
                      availableOnly,
                    )}
                    scroll={false}
                    aria-current={isCurrent ? 'true' : undefined}
                    className={`inline-flex h-8 items-center rounded-[9px] px-3 text-[13px] font-extrabold no-underline ${
                      isCurrent
                        ? 'bg-white text-[#1f1b18] shadow-[0_1px_3px_rgba(40,35,30,.15)]'
                        : 'text-[#5b5047]'
                    }`}
                  >
                    {SORT_LABELS[option]}
                  </Link>
                );
              })}
            </div>
          </div>
        </div>

        {cards.length > 0 ? (
          <div className="grid grid-cols-[repeat(auto-fill,minmax(260px,1fr))] gap-x-6 gap-y-8">
            {cards.map((card) => (
              <ListingCard key={card.id} card={card} />
            ))}
          </div>
        ) : totalCount === 0 ? (
          <p className="m-0 py-10 text-base font-bold text-[#4a433d]">
            Nothing here yet. Check back soon.{' '}
            <Link href="/shop" className="text-[#1f1b18]">
              Back to the shop
            </Link>
          </p>
        ) : (
          <p className="m-0 py-10 text-base font-bold text-[#4a433d]">
            Everything here is sold out right now.{' '}
            <Link
              href={divisionHref(shopDivision.slug, sort, false)}
              scroll={false}
              className="text-[#1f1b18]"
            >
              Show all
            </Link>
          </p>
        )}
      </main>
    </>
  );
}
