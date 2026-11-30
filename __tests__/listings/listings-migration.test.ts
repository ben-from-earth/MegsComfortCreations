import { readFileSync } from 'node:fs';
import path from 'node:path';

type JournalEntry = { tag: string; when: number };

describe('listings migrations', () => {
  test('databases that already applied print orders still gain listing tables', () => {
    const journal = JSON.parse(
      readFileSync(
        path.join(process.cwd(), 'app/db/migrations/meta/_journal.json'),
        'utf8',
      ),
    ) as { entries: JournalEntry[] };
    const whenByTag = new Map(
      journal.entries.map((entry) => [entry.tag, entry.when]),
    );
    const listingsWhen = whenByTag.get('0011_listings');
    const printOrdersWhen = whenByTag.get('0011_print_orders');
    const followUpWhen = whenByTag.get('0012_listings_if_missing');

    expect(listingsWhen).toBeLessThan(printOrdersWhen ?? 0);
    expect(followUpWhen).toBeGreaterThan(printOrdersWhen ?? 0);

    const sql = readFileSync(
      path.join(
        process.cwd(),
        'app/db/migrations/0012_listings_if_missing.sql',
      ),
      'utf8',
    );
    expect(sql).toMatch(/to_regclass\('public\.listings'\) IS NULL/);
    expect(sql).toContain('CREATE TABLE "listings"');
  });
});
