import { and, asc, desc, eq, inArray, ne, type SQL } from 'drizzle-orm';
import { db } from '@/db/client';
import {
  listingImages,
  listingOptionGroups,
  listingOptionValues,
  listings,
} from '@/db/schema';
import type { ShopDivisionSlug } from '@/shop/shop-divisions';
import {
  LOW_STOCK_THRESHOLD,
  type ListingInventoryMode,
  type ListingShippingSize,
} from 'lib/constants/listings';

const NEW_LISTING_WINDOW_MS = 21 * 24 * 60 * 60 * 1000;

export const MADE_TO_ORDER_MAX_QUANTITY = 10;

export const SHOP_LISTING_SORTS = [
  'featured',
  'newest',
  'price_asc',
  'price_desc',
] as const;
export type ShopListingSort = (typeof SHOP_LISTING_SORTS)[number];

export type ShopListingCard = {
  id: string;
  slug: string;
  division: ShopDivisionSlug;
  title: string;
  coverUrl: string | null;
  coverAlt: string;
  minPriceCents: number;
  hasPriceOptions: boolean;
  inventoryMode: ListingInventoryMode;
  personalizationEnabled: boolean;
  soldOut: boolean;
  badge: string | null;
  processingTime: string;
};

export type ShopListingImage = {
  id: string;
  url: string;
  altText: string;
  sortOrder: number;
};

export type ShopListingOptionValue = {
  id: string;
  name: string;
  priceDeltaCents: number;
  sortOrder: number;
};

export type ShopListingOptionGroup = {
  id: string;
  name: string;
  sortOrder: number;
  values: ShopListingOptionValue[];
};

export type ShopListing = {
  id: string;
  slug: string;
  division: ShopDivisionSlug;
  title: string;
  description: string;
  basePriceCents: number;
  inventoryMode: ListingInventoryMode;
  maxQty: number;
  soldOut: boolean;
  processingTime: string;
  shippingSize: ListingShippingSize;
  personalizationEnabled: boolean;
  personalizationInstructions: string;
  personalizationCharLimit: number | null;
  personalizationRequired: boolean;
  images: ShopListingImage[];
  optionGroups: ShopListingOptionGroup[];
};

type BadgeInput = {
  inventoryMode: ListingInventoryMode;
  stockQuantity: number | null;
  createdAt: Date;
  personalizationEnabled: boolean;
};

type SortableCard = ShopListingCard & {
  createdAt: Date;
  updatedAt: Date;
};

function isSoldOut(listing: {
  inventoryMode: ListingInventoryMode;
  stockQuantity: number | null;
}) {
  return listing.inventoryMode === 'tracked' && listing.stockQuantity === 0;
}

export function shopListingBadge(listing: BadgeInput, now: Date) {
  if (isSoldOut(listing)) return null;

  if (
    listing.inventoryMode === 'tracked' &&
    listing.stockQuantity !== null &&
    listing.stockQuantity >= 1 &&
    listing.stockQuantity <= LOW_STOCK_THRESHOLD
  ) {
    return `Only ${listing.stockQuantity} left`;
  }

  if (now.getTime() - listing.createdAt.getTime() <= NEW_LISTING_WINDOW_MS) {
    return 'New';
  }

  if (listing.personalizationEnabled) return 'Personalized';
  return null;
}

function listingMaxQty(listing: {
  inventoryMode: ListingInventoryMode;
  stockQuantity: number | null;
}) {
  if (listing.inventoryMode === 'made_to_order') {
    return MADE_TO_ORDER_MAX_QUANTITY;
  }
  return listing.stockQuantity ?? 0;
}

function priceForListing(
  basePriceCents: number,
  groups: Map<string, number[]> | undefined,
) {
  let extra = 0;
  let hasPriceOptions = false;
  if (!groups) return { minPriceCents: basePriceCents, hasPriceOptions };

  for (const deltas of groups.values()) {
    const firstDelta = deltas[0];
    if (firstDelta === undefined) continue;

    let cheapest = firstDelta;
    for (const delta of deltas) {
      if (delta > 0) hasPriceOptions = true;
      if (delta < cheapest) cheapest = delta;
    }
    extra += cheapest;
  }

  return { minPriceCents: basePriceCents + extra, hasPriceOptions };
}

function toPublicCard(card: SortableCard): ShopListingCard {
  return {
    id: card.id,
    slug: card.slug,
    division: card.division,
    title: card.title,
    coverUrl: card.coverUrl,
    coverAlt: card.coverAlt,
    minPriceCents: card.minPriceCents,
    hasPriceOptions: card.hasPriceOptions,
    inventoryMode: card.inventoryMode,
    personalizationEnabled: card.personalizationEnabled,
    soldOut: card.soldOut,
    badge: card.badge,
    processingTime: card.processingTime,
  };
}

function compareFeatured(a: SortableCard, b: SortableCard) {
  const stockRank = Number(a.soldOut) - Number(b.soldOut);
  if (stockRank !== 0) return stockRank;
  return b.updatedAt.getTime() - a.updatedAt.getTime();
}

function comparePrice(a: SortableCard, b: SortableCard, direction: 1 | -1) {
  const priceRank = (a.minPriceCents - b.minPriceCents) * direction;
  if (priceRank !== 0) return priceRank;
  return b.updatedAt.getTime() - a.updatedAt.getTime();
}

function sortCards(rows: SortableCard[], sort: ShopListingSort) {
  switch (sort) {
    case 'newest':
      return rows.toSorted(
        (a, b) => b.createdAt.getTime() - a.createdAt.getTime(),
      );
    case 'price_asc':
      return rows.toSorted((a, b) => comparePrice(a, b, 1));
    case 'price_desc':
      return rows.toSorted((a, b) => comparePrice(a, b, -1));
    case 'featured':
      return rows.toSorted(compareFeatured);
    default: {
      const unexpected: never = sort;
      throw new Error(`Unexpected shop sort ${unexpected}`);
    }
  }
}

async function loadSortableCards(where: SQL | undefined, now: Date) {
  const listingRows = await db
    .select({
      id: listings.id,
      slug: listings.slug,
      division: listings.division,
      title: listings.title,
      basePriceCents: listings.basePriceCents,
      inventoryMode: listings.inventoryMode,
      stockQuantity: listings.stockQuantity,
      processingTime: listings.processingTime,
      personalizationEnabled: listings.personalizationEnabled,
      createdAt: listings.createdAt,
      updatedAt: listings.updatedAt,
    })
    .from(listings)
    .where(where);

  if (listingRows.length === 0) return [];

  const listingIds = listingRows.map((row) => row.id);
  const [imageRows, optionRows] = await Promise.all([
    db
      .select({
        listingId: listingImages.listingId,
        path: listingImages.path,
        altText: listingImages.altText,
      })
      .from(listingImages)
      .where(inArray(listingImages.listingId, listingIds))
      .orderBy(asc(listingImages.sortOrder), asc(listingImages.createdAt)),
    db
      .select({
        listingId: listingOptionGroups.listingId,
        groupId: listingOptionValues.groupId,
        priceDeltaCents: listingOptionValues.priceDeltaCents,
      })
      .from(listingOptionValues)
      .innerJoin(
        listingOptionGroups,
        eq(listingOptionValues.groupId, listingOptionGroups.id),
      )
      .where(inArray(listingOptionGroups.listingId, listingIds)),
  ]);

  const coverByListing = new Map<string, { path: string; altText: string }>();
  for (const image of imageRows) {
    if (!coverByListing.has(image.listingId)) {
      coverByListing.set(image.listingId, {
        path: image.path,
        altText: image.altText,
      });
    }
  }

  const deltasByListing = new Map<string, Map<string, number[]>>();
  for (const option of optionRows) {
    let groups = deltasByListing.get(option.listingId);
    if (!groups) {
      groups = new Map();
      deltasByListing.set(option.listingId, groups);
    }
    const deltas = groups.get(option.groupId) ?? [];
    deltas.push(option.priceDeltaCents);
    groups.set(option.groupId, deltas);
  }

  return listingRows.map((listing) => {
    const cover = coverByListing.get(listing.id);
    const price = priceForListing(
      listing.basePriceCents,
      deltasByListing.get(listing.id),
    );
    return {
      id: listing.id,
      slug: listing.slug,
      division: listing.division,
      title: listing.title,
      coverUrl: cover?.path ?? null,
      coverAlt: cover?.altText ?? '',
      minPriceCents: price.minPriceCents,
      hasPriceOptions: price.hasPriceOptions,
      inventoryMode: listing.inventoryMode,
      personalizationEnabled: listing.personalizationEnabled,
      soldOut: isSoldOut(listing),
      badge: shopListingBadge(listing, now),
      processingTime: listing.processingTime,
      createdAt: listing.createdAt,
      updatedAt: listing.updatedAt,
    } satisfies SortableCard;
  });
}

export async function listDivisionListings(
  division: ShopDivisionSlug,
  options: { sort?: ShopListingSort; availableOnly?: boolean } = {},
) {
  const rows = await loadSortableCards(
    and(eq(listings.division, division), eq(listings.status, 'active')),
    new Date(),
  );
  const visible = options.availableOnly
    ? rows.filter((row) => !row.soldOut)
    : rows;
  const sorted = sortCards(visible, options.sort ?? 'featured');
  return { cards: sorted.map(toPublicCard), totalCount: rows.length };
}

export async function listRelated(
  division: ShopDivisionSlug,
  excludeId: string,
  limit = 4,
) {
  const idRows = await db
    .select({ id: listings.id })
    .from(listings)
    .where(
      and(
        eq(listings.division, division),
        eq(listings.status, 'active'),
        ne(listings.id, excludeId),
      ),
    )
    .orderBy(desc(listings.createdAt))
    .limit(limit);

  if (idRows.length === 0) return [];

  const rows = await loadSortableCards(
    inArray(
      listings.id,
      idRows.map((row) => row.id),
    ),
    new Date(),
  );
  return rows
    .toSorted((a, b) => b.createdAt.getTime() - a.createdAt.getTime())
    .map(toPublicCard);
}

export async function listNewArrivals(limit = 8) {
  const idRows = await db
    .select({ id: listings.id })
    .from(listings)
    .where(eq(listings.status, 'active'))
    .orderBy(desc(listings.createdAt))
    .limit(limit);

  if (idRows.length === 0) return [];

  const rows = await loadSortableCards(
    inArray(
      listings.id,
      idRows.map((row) => row.id),
    ),
    new Date(),
  );
  return rows
    .toSorted((a, b) => b.createdAt.getTime() - a.createdAt.getTime())
    .map(toPublicCard);
}

export async function getListingForShop(
  division: ShopDivisionSlug,
  slug: string,
) {
  const [listing] = await db
    .select({
      id: listings.id,
      slug: listings.slug,
      division: listings.division,
      title: listings.title,
      description: listings.description,
      status: listings.status,
      basePriceCents: listings.basePriceCents,
      inventoryMode: listings.inventoryMode,
      stockQuantity: listings.stockQuantity,
      processingTime: listings.processingTime,
      shippingSize: listings.shippingSize,
      personalizationEnabled: listings.personalizationEnabled,
      personalizationInstructions: listings.personalizationInstructions,
      personalizationCharLimit: listings.personalizationCharLimit,
      personalizationRequired: listings.personalizationRequired,
    })
    .from(listings)
    .where(eq(listings.slug, slug))
    .limit(1);

  if (!listing || listing.division !== division) return null;
  if (listing.status !== 'active' && listing.status !== 'hidden') return null;

  const [images, groups, values] = await Promise.all([
    db
      .select({
        id: listingImages.id,
        path: listingImages.path,
        altText: listingImages.altText,
        sortOrder: listingImages.sortOrder,
      })
      .from(listingImages)
      .where(eq(listingImages.listingId, listing.id))
      .orderBy(asc(listingImages.sortOrder), asc(listingImages.createdAt)),
    db
      .select({
        id: listingOptionGroups.id,
        name: listingOptionGroups.name,
        sortOrder: listingOptionGroups.sortOrder,
      })
      .from(listingOptionGroups)
      .where(eq(listingOptionGroups.listingId, listing.id))
      .orderBy(asc(listingOptionGroups.sortOrder)),
    db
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
      .where(eq(listingOptionGroups.listingId, listing.id))
      .orderBy(asc(listingOptionValues.sortOrder)),
  ]);

  const valuesByGroup = new Map<string, ShopListingOptionValue[]>();
  for (const value of values) {
    const current = valuesByGroup.get(value.groupId) ?? [];
    current.push({
      id: value.id,
      name: value.name,
      priceDeltaCents: value.priceDeltaCents,
      sortOrder: value.sortOrder,
    });
    valuesByGroup.set(value.groupId, current);
  }

  return {
    id: listing.id,
    slug: listing.slug,
    division: listing.division,
    title: listing.title,
    description: listing.description,
    basePriceCents: listing.basePriceCents,
    inventoryMode: listing.inventoryMode,
    maxQty: listingMaxQty(listing),
    soldOut: isSoldOut(listing),
    processingTime: listing.processingTime,
    shippingSize: listing.shippingSize,
    personalizationEnabled: listing.personalizationEnabled,
    personalizationInstructions: listing.personalizationInstructions,
    personalizationCharLimit: listing.personalizationCharLimit,
    personalizationRequired: listing.personalizationRequired,
    images: images.map((image) => ({
      id: image.id,
      url: image.path,
      altText: image.altText,
      sortOrder: image.sortOrder,
    })),
    optionGroups: groups.map((group) => ({
      id: group.id,
      name: group.name,
      sortOrder: group.sortOrder,
      values: valuesByGroup.get(group.id) ?? [],
    })),
  } satisfies ShopListing;
}
