import { TRPCError } from '@trpc/server';
import { router, adminProcedure } from 'lib/trpc/trpc';
import { z } from 'zod';
import type { SuccessfulGenreLinkUnlinkResponse } from 'lib/interfaces/global-interfaces';
import { db as defaultDb } from '@/db/client';
import { genres, genresBooks } from '@/db/schema';
import { and, asc, eq, ne, sql } from 'drizzle-orm';
import { cleanedGenreName, genreNameError } from 'lib/helpers/genre-name';

type AppDb = typeof defaultDb;

function genreConflict(name: string) {
  return new TRPCError({
    code: 'CONFLICT',
    message: `"${name}" is already on the list.`,
  });
}

function rejectGenreName(cleaned: string) {
  const message = genreNameError(cleaned);
  if (message !== null) {
    throw new TRPCError({ code: 'BAD_REQUEST', message });
  }
}

function isUniqueViolation(error: unknown) {
  let current: unknown = error;
  for (
    let depth = 0;
    depth < 5 && current !== null && current !== undefined;
    depth += 1
  ) {
    if (
      typeof current === 'object' &&
      'code' in current &&
      current.code === '23505'
    ) {
      return true;
    }
    current = current instanceof Error ? current.cause : undefined;
  }
  return false;
}

async function genreNameInUse(db: AppDb, cleaned: string, exceptId?: string) {
  const [existing] = await db
    .select({ genre: genres.genre })
    .from(genres)
    .where(
      exceptId === undefined
        ? sql`lower(${genres.genre}) = lower(${cleaned})`
        : and(
            sql`lower(${genres.genre}) = lower(${cleaned})`,
            ne(genres.id, exceptId),
          ),
    );
  return existing?.genre;
}

async function rethrowUnlessGenreConflict(
  db: AppDb,
  cleaned: string,
  error: unknown,
  exceptId?: string,
): Promise<never> {
  if (error instanceof TRPCError) {
    throw error;
  }
  if (!isUniqueViolation(error)) {
    throw error;
  }
  const takenName = await genreNameInUse(db, cleaned, exceptId);
  throw genreConflict(takenName ?? cleaned);
}

export const genresRouter = router({
  getAll: adminProcedure.query(async ({ ctx }) => {
    const db = ctx.db ?? defaultDb;
    const rows = await db
      .select({ genre: genres.genre })
      .from(genres)
      .orderBy(asc(genres.genre));
    const genreList = rows.map((row) => row.genre);
    return { message: 'Success', genres: genreList };
  }),

  listForEditor: adminProcedure.query(async ({ ctx }) => {
    const db = ctx.db ?? defaultDb;
    return db
      .select({
        id: genres.id,
        genre: genres.genre,
        bookCount: sql<number>`count(${genresBooks.id})::int`,
      })
      .from(genres)
      .leftJoin(genresBooks, eq(genresBooks.genreId, genres.id))
      .groupBy(genres.id, genres.genre)
      .orderBy(asc(genres.genre));
  }),

  create: adminProcedure
    .input(z.object({ genre: z.string() }))
    .mutation(async ({ input, ctx }) => {
      const db = ctx.db ?? defaultDb;
      const cleaned = cleanedGenreName(input.genre);
      rejectGenreName(cleaned);
      const takenName = await genreNameInUse(db, cleaned);
      if (takenName !== undefined) {
        throw genreConflict(takenName);
      }
      try {
        const [created] = await db
          .insert(genres)
          .values({ genre: cleaned })
          .returning({ id: genres.id, genre: genres.genre });
        if (!created) {
          throw new TRPCError({
            code: 'INTERNAL_SERVER_ERROR',
            message: 'The genre could not be saved.',
          });
        }
        return created;
      } catch (error) {
        return await rethrowUnlessGenreConflict(db, cleaned, error);
      }
    }),

  rename: adminProcedure
    .input(z.object({ id: z.uuid(), genre: z.string() }))
    .mutation(async ({ input, ctx }) => {
      const db = ctx.db ?? defaultDb;
      const [currentGenre] = await db
        .select({ id: genres.id, genre: genres.genre })
        .from(genres)
        .where(eq(genres.id, input.id));
      if (!currentGenre) {
        throw new TRPCError({
          code: 'NOT_FOUND',
          message: 'That genre is not on the list.',
        });
      }
      const cleaned = cleanedGenreName(input.genre);
      if (cleaned === currentGenre.genre) {
        return currentGenre;
      }
      rejectGenreName(cleaned);
      const takenName = await genreNameInUse(db, cleaned, input.id);
      if (takenName !== undefined) {
        throw genreConflict(takenName);
      }
      try {
        const [renamed] = await db
          .update(genres)
          .set({ genre: cleaned })
          .where(eq(genres.id, input.id))
          .returning({ id: genres.id, genre: genres.genre });
        if (!renamed) {
          throw new TRPCError({
            code: 'NOT_FOUND',
            message: 'That genre is not on the list.',
          });
        }
        return renamed;
      } catch (error) {
        return await rethrowUnlessGenreConflict(db, cleaned, error, input.id);
      }
    }),

  delete: adminProcedure
    .input(z.object({ id: z.uuid() }))
    .mutation(async ({ input, ctx }) => {
      const db = ctx.db ?? defaultDb;
      const [currentGenre] = await db
        .select({ id: genres.id })
        .from(genres)
        .where(eq(genres.id, input.id));
      if (!currentGenre) {
        throw new TRPCError({
          code: 'NOT_FOUND',
          message: 'That genre is not on the list.',
        });
      }
      const [linkRow] = await db
        .select({ bookCount: sql<number>`count(*)::int` })
        .from(genresBooks)
        .where(eq(genresBooks.genreId, input.id));
      await db.delete(genres).where(eq(genres.id, input.id));
      return { removedFromBooks: linkRow?.bookCount ?? 0 };
    }),

  getForBook: adminProcedure
    .input(z.object({ bookID: z.uuid() }))
    .query(async ({ input, ctx }) => {
      const db = ctx.db ?? defaultDb;
      const rows = await db
        .select({ genre: genres.genre })
        .from(genres)
        .innerJoin(genresBooks, eq(genresBooks.genreId, genres.id))
        .where(eq(genresBooks.bookId, input.bookID));
      const genreList = rows.map((row) => row.genre);
      return {
        message: `Successfully grabbed genres for bookID ${input.bookID}`,
        genres: genreList,
      };
    }),

  link: adminProcedure
    .input(
      z.object({
        bookID: z.uuid(),
        genres: z.array(z.string().min(1)),
      }),
    )
    .mutation(async ({ input, ctx }) => {
      const db = ctx.db ?? defaultDb;
      const responses: SuccessfulGenreLinkUnlinkResponse[] = [];
      for (const genre of input.genres) {
        const [genreRow] = await db
          .select({ id: genres.id })
          .from(genres)
          .where(eq(genres.genre, genre));

        if (!genreRow) {
          responses.push({
            message: `Genre "${genre}" not found in database.`,
            genre,
            bookID: input.bookID,
          });
          continue;
        }

        await db.insert(genresBooks).values({
          bookId: input.bookID,
          genreId: genreRow.id,
        });
        responses.push({
          message: 'Successful genre link',
          genre,
          bookID: input.bookID,
        });
      }
      return { genreResponses: responses };
    }),

  unlink: adminProcedure
    .input(
      z.object({
        bookID: z.uuid(),
        genres: z.array(z.string().min(1)),
      }),
    )
    .mutation(async ({ input, ctx }) => {
      const db = ctx.db ?? defaultDb;
      const responses: SuccessfulGenreLinkUnlinkResponse[] = [];
      for (const genreName of input.genres) {
        const [genreRow] = await db
          .select({ id: genres.id })
          .from(genres)
          .where(eq(genres.genre, genreName));

        if (genreRow) {
          await db
            .delete(genresBooks)
            .where(
              and(
                eq(genresBooks.bookId, input.bookID),
                eq(genresBooks.genreId, genreRow.id),
              ),
            );
        }
        responses.push({
          message: 'Successful genre unlink',
          genre: genreName,
          bookID: input.bookID,
        });
      }
      return { genreResponses: responses };
    }),
});
