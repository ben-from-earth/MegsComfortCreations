DO $migrate$
BEGIN
  IF NOT EXISTS (
    SELECT 1
    FROM pg_type t
    JOIN pg_namespace n ON n.oid = t.typnamespace
    WHERE n.nspname = 'public'
      AND t.typname = 'listing_status'
  ) THEN
    CREATE TYPE "public"."listing_status" AS ENUM('draft', 'active', 'hidden');
  END IF;

  IF NOT EXISTS (
    SELECT 1
    FROM pg_type t
    JOIN pg_namespace n ON n.oid = t.typnamespace
    WHERE n.nspname = 'public'
      AND t.typname = 'listing_inventory_mode'
  ) THEN
    CREATE TYPE "public"."listing_inventory_mode" AS ENUM('made_to_order', 'tracked');
  END IF;

  IF NOT EXISTS (
    SELECT 1
    FROM pg_type t
    JOIN pg_namespace n ON n.oid = t.typnamespace
    WHERE n.nspname = 'public'
      AND t.typname = 'listing_shipping_size'
  ) THEN
    CREATE TYPE "public"."listing_shipping_size" AS ENUM('letter', 'small_package', 'large_package');
  END IF;

  IF NOT EXISTS (
    SELECT 1
    FROM pg_type t
    JOIN pg_namespace n ON n.oid = t.typnamespace
    WHERE n.nspname = 'public'
      AND t.typname = 'shop_division'
  ) THEN
    CREATE TYPE "public"."shop_division" AS ENUM('custom-ornaments', 'stickers', 'bookmarks', 'miniatures', '3d-printing', 'earrings');
  END IF;

  IF to_regclass('public.listings') IS NULL THEN
    CREATE TABLE "listings" (
      "id" uuid PRIMARY KEY DEFAULT gen_random_uuid() NOT NULL,
      "slug" text NOT NULL,
      "title" text NOT NULL,
      "division" "shop_division" NOT NULL,
      "description" text DEFAULT '' NOT NULL,
      "tags" text[] DEFAULT '{}'::text[] NOT NULL,
      "status" "listing_status" DEFAULT 'draft' NOT NULL,
      "base_price_cents" integer NOT NULL,
      "inventory_mode" "listing_inventory_mode" DEFAULT 'made_to_order' NOT NULL,
      "stock_quantity" integer,
      "processing_time" text DEFAULT '' NOT NULL,
      "shipping_size" "listing_shipping_size" DEFAULT 'small_package' NOT NULL,
      "personalization_enabled" boolean DEFAULT false NOT NULL,
      "personalization_instructions" text DEFAULT '' NOT NULL,
      "personalization_char_limit" integer,
      "personalization_required" boolean DEFAULT true NOT NULL,
      "created_at" timestamp DEFAULT now() NOT NULL,
      "updated_at" timestamp DEFAULT now() NOT NULL,
      CONSTRAINT "listings_slug_unique" UNIQUE("slug"),
      CONSTRAINT "listings_base_price_cents_check" CHECK ("base_price_cents" >= 0),
      CONSTRAINT "listings_stock_quantity_check" CHECK ((
        ("inventory_mode" = 'made_to_order' AND "stock_quantity" IS NULL)
        OR (
          "inventory_mode" = 'tracked'
          AND "stock_quantity" IS NOT NULL
          AND "stock_quantity" >= 0
        )
      ))
    );

    CREATE TABLE "listing_images" (
      "id" uuid PRIMARY KEY DEFAULT gen_random_uuid() NOT NULL,
      "listing_id" uuid NOT NULL,
      "path" text NOT NULL,
      "alt_text" text DEFAULT '' NOT NULL,
      "mime_type" text,
      "size_bytes" integer,
      "sort_order" integer NOT NULL,
      "created_at" timestamp DEFAULT now() NOT NULL
    );

    CREATE TABLE "listing_option_groups" (
      "id" uuid PRIMARY KEY DEFAULT gen_random_uuid() NOT NULL,
      "listing_id" uuid NOT NULL,
      "name" text NOT NULL,
      "sort_order" integer NOT NULL
    );

    CREATE TABLE "listing_option_values" (
      "id" uuid PRIMARY KEY DEFAULT gen_random_uuid() NOT NULL,
      "group_id" uuid NOT NULL,
      "name" text NOT NULL,
      "price_delta_cents" integer DEFAULT 0 NOT NULL,
      "sort_order" integer NOT NULL,
      CONSTRAINT "listing_option_values_price_delta_cents_check" CHECK ("price_delta_cents" >= 0)
    );

    ALTER TABLE "listing_images" ADD CONSTRAINT "listing_images_listing_id_listings_id_fk" FOREIGN KEY ("listing_id") REFERENCES "public"."listings"("id") ON DELETE cascade ON UPDATE no action;
    ALTER TABLE "listing_option_groups" ADD CONSTRAINT "listing_option_groups_listing_id_listings_id_fk" FOREIGN KEY ("listing_id") REFERENCES "public"."listings"("id") ON DELETE cascade ON UPDATE no action;
    ALTER TABLE "listing_option_values" ADD CONSTRAINT "listing_option_values_group_id_listing_option_groups_id_fk" FOREIGN KEY ("group_id") REFERENCES "public"."listing_option_groups"("id") ON DELETE cascade ON UPDATE no action;

    CREATE INDEX "listings_division_status_idx" ON "listings" USING btree ("division","status");
    CREATE INDEX "listings_updated_at_idx" ON "listings" USING btree ("updated_at");
    CREATE INDEX "listing_images_listing_id_sort_order_idx" ON "listing_images" USING btree ("listing_id","sort_order");
  END IF;
END
$migrate$;
