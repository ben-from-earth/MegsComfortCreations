import { asc, eq, inArray } from 'drizzle-orm';
import { z } from 'zod';
import { db as defaultDb, type DbExecutor } from '@/db/client';
import {
  listingImages,
  listingOptionGroups,
  listingOptionValues,
  listings,
} from '@/db/schema';
import { SHOP_DIVISION_SLUGS } from '@/shop/shop-divisions';
import {
  priceCartLines,
  type PriceCartListing,
  type PriceCartRequestLine,
} from 'lib/shop/price-cart';
import { publicProcedure, router } from 'lib/trpc/trpc';

const priceCartLineInput = z.object({
  lineId: z.string().min(1),
  listingId: z.uuid(),
  optionValueIds: z.array(z.uuid()),
  personalization: z.string().nullable(),
  quantity: z.number().int().nonnegative(),
  unitPriceCents: z.number().int().nonnegative(),
  title: z.string(),
  slug: z.string(),
  division: z.enum(SHOP_DIVISION_SLUGS),
  coverUrl: z.string().nullable(),
  optionLabels: z.array(z.string()),
});

async function loadPriceCartListings(
  database: DbExecutor,
  listingIds: string[],
) {
  const uniqueIds = [...new Set(listingIds)];
  if (uniqueIds.length === 0) return [];

  const listingRows = await database
    .select({
      id: listings.id,
      slug: listings.slug,
      division: listings.division,
      title: listings.title,
      status: listings.status,
      basePriceCents: listings.basePriceCents,
      inventoryMode: listings.inventoryMode,
      stockQuantity: listings.stockQuantity,
      personalizationEnabled: listings.personalizationEnabled,
      personalizationRequired: listings.personalizationRequired,
      personalizationCharLimit: listings.personalizationCharLimit,
    })
    .from(listings)
    .where(inArray(listings.id, uniqueIds));

  if (listingRows.length === 0) return [];

  const foundIds = listingRows.map((listing) => listing.id);
  const [imageRows, groupRows, valueRows] = await Promise.all([
    database
      .select({
        listingId: listingImages.listingId,
        path: listingImages.path,
      })
      .from(listingImages)
      .where(inArray(listingImages.listingId, foundIds))
      .orderBy(asc(listingImages.sortOrder), asc(listingImages.createdAt)),
    database
      .select({
        id: listingOptionGroups.id,
        listingId: listingOptionGroups.listingId,
        name: listingOptionGroups.name,
        sortOrder: listingOptionGroups.sortOrder,
      })
      .from(listingOptionGroups)
      .where(inArray(listingOptionGroups.listingId, foundIds))
      .orderBy(asc(listingOptionGroups.sortOrder)),
    database
      .select({
        id: listingOptionValues.id,
        groupId: listingOptionValues.groupId,
        name: listingOptionValues.name,
        priceDeltaCents: listingOptionValues.priceDeltaCents,
        sortOrder: listingOptionValues.sortOrder,
      })
      .from(listingOptionValues)
      .innerJoin(
        listingOptionGroups,
        eq(listingOptionValues.groupId, listingOptionGroups.id),
      )
      .where(inArray(listingOptionGroups.listingId, foundIds))
      .orderBy(asc(listingOptionValues.sortOrder)),
  ]);

  const coverByListing = new Map<string, string>();
  for (const image of imageRows) {
    if (!coverByListing.has(image.listingId)) {
      coverByListing.set(image.listingId, image.path);
    }
  }

  const valuesByGroup = new Map<string, PriceCartListing['optionGroups'][number]['values']>();
  for (const value of valueRows) {
    const current = valuesByGroup.get(value.groupId) ?? [];
    current.push({
      id: value.id,
      name: value.name,
      priceDeltaCents: value.priceDeltaCents,
      sortOrder: value.sortOrder,
    });
    valuesByGroup.set(value.groupId, current);
  }

  const groupsByListing = new Map<string, PriceCartListing['optionGroups']>();
  for (const group of groupRows) {
    const current = groupsByListing.get(group.listingId) ?? [];
    current.push({
      id: group.id,
      name: group.name,
      sortOrder: group.sortOrder,
      values: valuesByGroup.get(group.id) ?? [],
    });
    groupsByListing.set(group.listingId, current);
  }

  return listingRows.map((listing) => ({
    ...listing,
    coverUrl: coverByListing.get(listing.id) ?? null,
    optionGroups: groupsByListing.get(listing.id) ?? [],
  })) satisfies PriceCartListing[];
}

export const shopRouter = router({
  priceCart: publicProcedure
    .input(z.object({ lines: z.array(priceCartLineInput) }))
    .query(async ({ ctx, input }) => {
      const database = ctx.db ?? defaultDb;
      const loaded = await loadPriceCartListings(
        database,
        input.lines.map((line) => line.listingId),
      );
      return priceCartLines(input.lines satisfies PriceCartRequestLine[], loaded);
    }),
});
