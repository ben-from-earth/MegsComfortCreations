import { TRPCError } from '@trpc/server';
import {
  and,
  asc,
  desc,
  eq,
  ilike,
  inArray,
  like,
  or,
  type SQL,
} from 'drizzle-orm';
import { z } from 'zod';
import { db as defaultDb, type DbExecutor } from '@/db/client';
import {
  listingImages,
  listingOptionGroups,
  listingOptionValues,
  listings,
} from '@/db/schema';
import {
  listingFormSchema,
  toListingWriteInput,
  type ListingWriteInput,
} from '@/listings/listing-form-schema';
import { SHOP_DIVISION_SLUGS } from '@/shop/shop-divisions';
import type { ListingInventoryMode } from 'lib/constants/listings';
import { nextAvailableSlug, toListingSlug } from 'lib/helpers/listing-slug';
import { persistUploadedImageToS3 } from 'lib/media-storage/local-image-storage';
import { adminProcedure, router } from 'lib/trpc/trpc';

const SLUG_CONFLICT_MESSAGE = 'That URL is already used by another listing';
const MAX_LISTING_IMAGE_BYTES = 5 * 1024 * 1024;
const LISTING_IMAGE_MIME_TYPES = [
  'image/jpeg',
  'image/png',
  'image/webp',
] as const;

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

function listingColumns(input: ListingWriteInput) {
  return {
    title: input.title,
    division: input.division,
    description: input.description,
    tags: input.tags,
    status: input.status,
    basePriceCents: input.basePriceCents,
    inventoryMode: input.inventoryMode,
    stockQuantity: input.stockQuantity,
    processingTime: input.processingTime,
    shippingSize: input.shippingSize,
    personalizationEnabled: input.personalization.enabled,
    personalizationInstructions: input.personalization.instructions,
    personalizationCharLimit: input.personalization.charLimit,
    personalizationRequired: input.personalization.required,
  };
}

async function insertListingChildren(
  tx: DbExecutor,
  listingId: string,
  input: ListingWriteInput,
) {
  if (input.images.length > 0) {
    await tx.insert(listingImages).values(
      input.images.map((image, index) => ({
        listingId,
        path: image.url,
        altText: image.altText,
        mimeType: image.mimeType,
        sizeBytes: image.sizeBytes,
        sortOrder: index,
      })),
    );
  }

  for (const [groupIndex, group] of input.optionGroups.entries()) {
    const [insertedGroup] = await tx
      .insert(listingOptionGroups)
      .values({ listingId, name: group.name, sortOrder: groupIndex })
      .returning({ id: listingOptionGroups.id });
    await tx.insert(listingOptionValues).values(
      group.values.map((value, valueIndex) => ({
        groupId: insertedGroup.id,
        name: value.name,
        priceDeltaCents: value.priceDeltaCents,
        sortOrder: valueIndex,
      })),
    );
  }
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

  create: adminProcedure
    .input(listingFormSchema)
    .mutation(async ({ ctx, input }) => {
      const db = ctx.db ?? defaultDb;
      const writeInput = toListingWriteInput(input);
      const baseSlug = toListingSlug(writeInput.title) || 'listing';

      try {
        return await db.transaction(async (tx) => {
          const takenRows = await tx
            .select({ slug: listings.slug })
            .from(listings)
            .where(
              or(
                eq(listings.slug, baseSlug),
                like(listings.slug, `${baseSlug}-%`),
              ),
            );
          const slug = nextAvailableSlug(
            baseSlug,
            new Set(takenRows.map((row) => row.slug)),
          );

          const [inserted] = await tx
            .insert(listings)
            .values({ ...listingColumns(writeInput), slug })
            .returning({ id: listings.id, slug: listings.slug });
          await insertListingChildren(tx, inserted.id, writeInput);
          return inserted;
        });
      } catch (error) {
        const cause = error instanceof Error ? error.cause : undefined;
        const isSlugConflict = [error, cause].some(
          (candidate) =>
            typeof candidate === 'object' &&
            candidate !== null &&
            'constraint' in candidate &&
            candidate.constraint === 'listings_slug_unique',
        );
        if (isSlugConflict) {
          throw new TRPCError({
            code: 'CONFLICT',
            message: SLUG_CONFLICT_MESSAGE,
          });
        }
        throw error;
      }
    }),

  update: adminProcedure
    .input(z.object({ id: z.uuid(), listing: listingFormSchema }))
    .mutation(async ({ ctx, input }) => {
      const db = ctx.db ?? defaultDb;
      const writeInput = toListingWriteInput(input.listing);

      try {
        return await db.transaction(async (tx) => {
          const [updated] = await tx
            .update(listings)
            .set({
              ...listingColumns(writeInput),
              ...(writeInput.slug ? { slug: writeInput.slug } : {}),
            })
            .where(eq(listings.id, input.id))
            .returning({ id: listings.id, slug: listings.slug });
          if (!updated) {
            throw new TRPCError({
              code: 'NOT_FOUND',
              message: 'Listing not found',
            });
          }

          await tx
            .delete(listingImages)
            .where(eq(listingImages.listingId, input.id));
          await tx
            .delete(listingOptionGroups)
            .where(eq(listingOptionGroups.listingId, input.id));
          await insertListingChildren(tx, input.id, writeInput);
          return updated;
        });
      } catch (error) {
        const cause = error instanceof Error ? error.cause : undefined;
        const isSlugConflict = [error, cause].some(
          (candidate) =>
            typeof candidate === 'object' &&
            candidate !== null &&
            'constraint' in candidate &&
            candidate.constraint === 'listings_slug_unique',
        );
        if (isSlugConflict) {
          throw new TRPCError({
            code: 'CONFLICT',
            message: SLUG_CONFLICT_MESSAGE,
          });
        }
        throw error;
      }
    }),

  delete: adminProcedure
    .input(z.object({ id: z.uuid() }))
    .mutation(async ({ ctx, input }) => {
      const db = ctx.db ?? defaultDb;
      const [deleted] = await db
        .delete(listings)
        .where(eq(listings.id, input.id))
        .returning({ id: listings.id });
      if (!deleted) {
        throw new TRPCError({
          code: 'NOT_FOUND',
          message: 'Listing not found',
        });
      }
      return deleted;
    }),

  uploadImage: adminProcedure
    .input(
      z.object({
        listingKey: z.uuid(),
        sortOrder: z.number().int().nonnegative(),
        fileName: z.string().min(1),
        mimeType: z.enum(LISTING_IMAGE_MIME_TYPES),
        dataBase64: z.string().min(1),
      }),
    )
    .mutation(async ({ input }) => {
      const fileBuffer = Buffer.from(input.dataBase64, 'base64');
      if (!fileBuffer || fileBuffer.length === 0) {
        throw new TRPCError({
          code: 'BAD_REQUEST',
          message: 'Uploaded file payload is empty or invalid.',
        });
      }
      if (fileBuffer.length > MAX_LISTING_IMAGE_BYTES) {
        throw new TRPCError({
          code: 'BAD_REQUEST',
          message: 'Uploaded image is larger than 5 MB.',
        });
      }

      let detectedMime: string | undefined;
      try {
        const { fileTypeFromBuffer } = await import('file-type');
        detectedMime = (await fileTypeFromBuffer(fileBuffer))?.mime;
      } catch (error) {
        if (
          !(
            error instanceof Error &&
            error.message.includes("Cannot find module 'file-type'")
          )
        ) {
          throw error;
        }
      }
      if (
        detectedMime !== undefined &&
        !LISTING_IMAGE_MIME_TYPES.some((allowed) => allowed === detectedMime)
      ) {
        throw new TRPCError({
          code: 'BAD_REQUEST',
          message: 'Listing photos must be jpeg, png, or webp.',
        });
      }

      const uploadedImage = await persistUploadedImageToS3({
        imageBuffer: fileBuffer,
        mediaType: 'listing',
        mediaId: input.listingKey,
        sortOrder: input.sortOrder,
        fileName: input.fileName,
        mimeType: input.mimeType,
      });

      return {
        url: uploadedImage.publicPath,
        mimeType: uploadedImage.mimeType,
        sizeBytes: uploadedImage.sizeBytes,
      };
    }),
});
