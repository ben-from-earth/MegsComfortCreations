INSERT INTO "genres" ("genre") VALUES
  ('Children''s Fiction'),
  ('Middle-Grade Fiction'),
  ('Young Adult Fiction'),
  ('New Adult Fiction'),
  ('Romance'),
  ('Contemporary Fiction'),
  ('Spicy Romance (18+)'),
  ('LGBTQ'),
  ('Romantasy'),
  ('Fantasy'),
  ('Historical Fiction'),
  ('Mystery'),
  ('Thriller'),
  ('Horror'),
  ('Science Fiction'),
  ('Classic Literature'),
  ('Memoir'),
  ('History'),
  ('Philosophy'),
  ('Anthology')
ON CONFLICT ("genre") DO NOTHING;
--> statement-breakpoint
CREATE UNIQUE INDEX IF NOT EXISTS "genres_genre_lower_unique" ON "genres" (lower("genre"));
