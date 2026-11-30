import type { Metadata } from 'next';
import CategoryTiles from '@/components/home/category-tiles';
import ListingCard from '@/shop/listing-card';
import { listNewArrivals } from 'lib/shop/shop-queries';

export const revalidate = 300;

export const metadata: Metadata = {
  title: 'Shop · Comfort Creations by Meg',
  description: 'Handmade bookish keepsakes by Meg.',
};

export default async function ShopPage() {
  const newArrivals = await listNewArrivals(8);

  return (
    <>
      <CategoryTiles />
      <main className="mx-auto box-border flex max-w-[1320px] flex-col gap-5.5 px-10 pt-10 pb-16">
        <h1 className="m-0 font-(family-name:--font-dm-serif-display) text-[32px] font-normal">
          All new arrivals
        </h1>
        {newArrivals.length > 0 ? (
          <div className="grid grid-cols-[repeat(auto-fill,minmax(260px,1fr))] gap-x-6 gap-y-8">
            {newArrivals.map((card) => (
              <ListingCard key={card.id} card={card} />
            ))}
          </div>
        ) : (
          <p className="m-0 py-10 text-base font-bold text-[#4a433d]">
            Nothing here yet. Check back soon.
          </p>
        )}
      </main>
    </>
  );
}
