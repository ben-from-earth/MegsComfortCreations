import type { Metadata } from 'next';
import Link from 'next/link';
import { notFound } from 'next/navigation';
import { cache } from 'react';
import ListingBuyBox from '@/shop/listing-buy-box';
import ListingCard from '@/shop/listing-card';
import ListingGallery from '@/shop/listing-gallery';
import { SHOP_DIVISIONS } from '@/shop/shop-divisions';
import { getListingForShop, listRelated } from 'lib/shop/shop-queries';

export const revalidate = 300;

type ShopListingPageProps = {
  params: Promise<{ division: string; slug: string }>;
};

const loadListing = cache(async (division: string, slug: string) => {
  const shopDivision = SHOP_DIVISIONS.find(
    (candidate) => candidate.slug === division,
  );
  if (!shopDivision) return null;
  const listing = await getListingForShop(shopDivision.slug, slug);
  return listing ? { shopDivision, listing } : null;
});

export function generateStaticParams() {
  return [];
}

export async function generateMetadata({
  params,
}: ShopListingPageProps): Promise<Metadata> {
  const { division, slug } = await params;
  const loaded = await loadListing(division, slug);
  if (!loaded) return {};

  const { listing } = loaded;
  const cover = listing.images[0];
  return {
    title: `${listing.title} · Comfort Creations by Meg`,
    description: listing.description.slice(0, 155),
    openGraph: cover
      ? { images: [{ url: cover.url, alt: cover.altText || listing.title }] }
      : undefined,
  };
}

export default async function ShopListingPage({
  params,
}: ShopListingPageProps) {
  const { division, slug } = await params;
  const loaded = await loadListing(division, slug);
  if (!loaded) notFound();

  const { shopDivision, listing } = loaded;
  const related = await listRelated(shopDivision.slug, listing.id);

  return (
    <main className="mx-auto box-border flex max-w-[1320px] flex-col gap-7 px-10 pt-6 pb-18">
      <nav
        aria-label="Breadcrumb"
        className="text-xs font-extrabold tracking-[1.6px] text-[#6b4a2a] uppercase"
      >
        <Link href="/shop" className="text-[#6b4a2a]">
          Shop
        </Link>{' '}
        <span aria-hidden="true">/</span>{' '}
        <Link href={`/shop/${shopDivision.slug}`} className="text-[#6b4a2a]">
          {shopDivision.label}
        </Link>{' '}
        <span aria-hidden="true">/</span>{' '}
        <span className="text-[#1f1b18]">{listing.title}</span>
      </nav>

      <div className="flex flex-wrap items-start gap-12">
        <div className="min-w-0 flex-[1_1_520px]">
          <ListingGallery images={listing.images} title={listing.title} />
        </div>
        <div className="min-w-0 flex-[1_1_420px]">
          <ListingBuyBox
            listing={listing}
            divisionLabel={shopDivision.label}
            care={shopDivision.care}
          />
        </div>
      </div>

      {related.length > 0 ? (
        <section
          aria-labelledby="more-listings-heading"
          className="mt-3 flex flex-col gap-4.5"
        >
          <div className="flex items-baseline justify-between gap-3">
            <h2
              id="more-listings-heading"
              className="m-0 font-(family-name:--font-dm-serif-display) text-[32px] font-normal"
            >
              More {shopDivision.label.toLowerCase()}
            </h2>
            <Link
              href={`/shop/${shopDivision.slug}`}
              className="text-[13px] font-extrabold tracking-[1.6px] text-[#1f1b18] uppercase"
            >
              See all →
            </Link>
          </div>
          <div className="grid grid-cols-[repeat(auto-fill,minmax(240px,1fr))] gap-6">
            {related.map((card) => (
              <ListingCard key={card.id} card={card} />
            ))}
          </div>
        </section>
      ) : null}
    </main>
  );
}
