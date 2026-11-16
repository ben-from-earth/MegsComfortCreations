import { TRPCError } from '@trpc/server';
import { and, asc, desc, eq, ilike, inArray, type SQL } from 'drizzle-orm';
import { z } from 'zod';
import { db as defaultDb } from '@/db/client';
import {
  listingImages,
  listingOptionGroups,
  listingOptionValues,
  listings,
} from '@/db/schema';
import { SHOP_DIVISION_SLUGS } from '@/shop/shop-divisions';
import type { ListingInventoryMode } from 'lib/constants/listings';
import { adminProcedure, router } from 'lib/trpc/trpc';

const LISTING_LIST_STATUSES = ['active', 'draft', 'sold_out', 'hidden'] as const;

function isSoldOut(row: {
  inventoryMode: ListingInventoryMode;
  stockQuantity: number | null;
}) {
  return row.inventoryMode === 'tracked' && row.stockQuantity === 0;
}

function titleContains(query: string) {
  const escaped = query.replace(/[\\%_]/g, (character) => `\\${character}`);
  return ilike(listings.title, `%${escaped}%`);
}

function optionSummary(
  groups: { name: string; valueCount: number }[],
  personalized: boolean,
) {
  const details = groups
    .map((group) => `${group.name}: ${group.valueCount}`)
    .join(' · ');
  if (!details) {
    return personalized ? 'Personalized' : '';
  }
  return personalized ? `Personalized · ${details}` : details;
}

export const listingsRouter = router({
  list: adminProcedure
    .input(
      z.object({
        query: z.string().optional(),
        division: z.enum(SHOP_DIVISION_SLUGS).optional(),
        status: z.enum(LISTING_LIST_STATUSES).optional(),
      }),
    )
    .query(async ({ ctx, input }) => {
      const db = ctx.db ?? defaultDb;
      const trimmedQuery = input.query?.trim() ?? '';
      const filters: SQL[] = [];
      if (trimmedQuery) {
        filters.push(titleContains(trimmedQuery));
      }
      if (input.division) {
        filters.push(eq(listings.division, input.division));
      }
      const matchedWhere = filters.length > 0 ? and(...filters) : undefined;

      const [totalRows, matchedRows] = await Promise.all([
        db
          .select({
            status: listings.status,
            inventoryMode: listings.inventoryMode,
            stockQuantity: listings.stockQuantity,
          })
          .from(listings),
        db
          .select({
            id: listings.id,
            slug: listings.slug,
            title: listings.title,
            division: listings.division,
            status: listings.status,
            basePriceCents: listings.basePriceCents,
            inventoryMode: listings.inventoryMode,
            stockQuantity: listings.stockQuantity,
            updatedAt: listings.updatedAt,
            personalizationEnabled: listings.personalizationEnabled,
          })
          .from(listings)
          .where(matchedWhere)
          .orderBy(desc(listings.updatedAt)),
      ]);

      const listingIds = matchedRows.map((row) => row.id);
      const [coverRows, groupRows, valueRows] =
        listingIds.length === 0
          ? [[], [], []]
          : await Promise.all([
              db
                .select({
                  listingId: listingImages.listingId,
                  path: listingImages.path,
                })
                .from(listingImages)
                .where(
                  and(
                    inArray(listingImages.listingId, listingIds),
                    eq(listingImages.sortOrder, 0),
                  ),
                ),
              db
                .select({
                  id: listingOptionGroups.id,
                  listingId: listingOptionGroups.listingId,
                  name: listingOptionGroups.name,
                  sortOrder: listingOptionGroups.sortOrder,
                })
                .from(listingOptionGroups)
                .where(inArray(listingOptionGroups.listingId, listingIds))
                .orderBy(asc(listingOptionGroups.sortOrder)),
              db
                .select({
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

      const coverByListing = new Map<string, string>();
      for (const cover of coverRows) {
        if (!coverByListing.has(cover.listingId)) {
          coverByListing.set(cover.listingId, cover.path);
        }
      }

      const valueStats = new Map<
        string,
        { count: number; surcharge: boolean }
      >();
      for (const value of valueRows) {
        const current = valueStats.get(value.groupId) ?? {
          count: 0,
          surcharge: false,
        };
        current.count += 1;
        if (value.priceDeltaCents > 0) {
          current.surcharge = true;
        }
        valueStats.set(value.groupId, current);
      }

      const groupsByListing = new Map<
        string,
        { name: string; sortOrder: number; valueCount: number; surcharge: boolean }[]
      >();
      for (const group of groupRows) {
        const stats = valueStats.get(group.id) ?? {
          count: 0,
          surcharge: false,
        };
        const current = groupsByListing.get(group.listingId) ?? [];
        current.push({
          name: group.name,
          sortOrder: group.sortOrder,
          valueCount: stats.count,
          surcharge: stats.surcharge,
        });
        groupsByListing.set(group.listingId, current);
      }

      const rows = matchedRows.flatMap((row) => {
        const soldOut = isSoldOut(row);
        if (input.status === 'sold_out' && !soldOut) {
          return [];
        }
        if (input.status === 'active' && (row.status !== 'active' || soldOut)) {
          return [];
        }
        if (
          (input.status === 'draft' || input.status === 'hidden') &&
          row.status !== input.status
        ) {
          return [];
        }

        const groups = (groupsByListing.get(row.id) ?? []).toSorted(
          (left, right) => left.sortOrder - right.sortOrder,
        );
        return [
          {
            id: row.id,
            slug: row.slug,
            title: row.title,
            division: row.division,
            status: row.status,
            soldOut,
            basePriceCents: row.basePriceCents,
            hasOptionSurcharge: groups.some((group) => group.surcharge),
            inventoryMode: row.inventoryMode,
            stockQuantity: row.stockQuantity,
            updatedAt: row.updatedAt,
            coverUrl: coverByListing.get(row.id) ?? null,
            optionSummary: optionSummary(
              groups,
              row.personalizationEnabled,
            ),
          },
        ];
      });

      const countStatus = (
        source: typeof totalRows,
        status: (typeof LISTING_LIST_STATUSES)[number] | 'all',
      ) =>
        source.filter((row) => {
          if (status === 'all') {
            return true;
          }
          if (status === 'sold_out') {
            return isSoldOut(row);
          }
          if (status === 'active') {
            return row.status === 'active' && !isSoldOut(row);
          }
          return row.status === status;
        }).length;

      return {
        rows,
        statusCounts: {
          all: matchedRows.length,
          active: countStatus(matchedRows, 'active'),
          draft: countStatus(matchedRows, 'draft'),
          sold_out: countStatus(matchedRows, 'sold_out'),
          hidden: countStatus(matchedRows, 'hidden'),
        },
        totals: {
          all: totalRows.length,
          active: countStatus(totalRows, 'active'),
          draft: countStatus(totalRows, 'draft'),
        },
      };
    }),

  get: adminProcedure
    .input(z.object({ id: z.uuid() }))
    .query(async ({ ctx, input }) => {
      const db = ctx.db ?? defaultDb;
      const [listing] = await db
        .select()
        .from(listings)
        .where(eq(listings.id, input.id))
        .limit(1);
      if (!listing) {
        throw new TRPCError({
          code: 'NOT_FOUND',
          message: 'Listing not found',
        });
      }

      const [images, groups, values] = await Promise.all([
        db
          .select()
          .from(listingImages)
          .where(eq(listingImages.listingId, listing.id))
          .orderBy(asc(listingImages.sortOrder)),
        db
          .select()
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

      return {
        ...listing,
        images,
        optionGroups: groups.map((group) => ({
          ...group,
          values: values.filter((value) => value.groupId === group.id),
        })),
      };
    }),
});
