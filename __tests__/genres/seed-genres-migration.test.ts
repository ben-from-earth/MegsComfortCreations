import { readFileSync } from 'node:fs';
import path from 'node:path';

type JournalEntry = { tag: string; when: number };

const SEEDED_GENRE_SQL = [
  "Children''s Fiction",
  'Middle-Grade Fiction',
  'Young Adult Fiction',
  'New Adult Fiction',
  'Romance',
  'Contemporary Fiction',
  'Spicy Romance (18+)',
  'LGBTQ',
  'Romantasy',
  'Fantasy',
  'Historical Fiction',
  'Mystery',
  'Thriller',
  'Horror',
  'Science Fiction',
  'Classic Literature',
  'Memoir',
  'History',
  'Philosophy',
  'Anthology',
] as const;

describe('seed genres migration', () => {
  test('runs after user order updates and seeds the original genre names', () => {
    const journal = JSON.parse(
      readFileSync(
        path.join(process.cwd(), 'app/db/migrations/meta/_journal.json'),
        'utf8',
      ),
    ) as { entries: JournalEntry[] };
    const whenByTag = new Map(
      journal.entries.map((entry) => [entry.tag, entry.when]),
    );
    const previousWhen = whenByTag.get('0013_user_order_updates');
    const seedWhen = whenByTag.get('0014_seed_genres');

    expect(seedWhen).toBeGreaterThan(previousWhen ?? 0);

    const sql = readFileSync(
      path.join(process.cwd(), 'app/db/migrations/0014_seed_genres.sql'),
      'utf8',
    );
    for (const genre of SEEDED_GENRE_SQL) {
      expect(sql).toContain(`'${genre}'`);
    }
    expect(sql).toContain('ON CONFLICT ("genre") DO NOTHING');
    expect(sql).toContain('genres_genre_lower_unique');
  });
});