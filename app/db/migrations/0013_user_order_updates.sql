ALTER TABLE "user" ADD COLUMN IF NOT EXISTS "order_updates" boolean DEFAULT false NOT NULL;
