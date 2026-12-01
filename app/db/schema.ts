import {
  pgTable,
  pgEnum,
  uuid,
  text,
  integer,
  timestamp,
  boolean,
  date,
  index,
  unique,
  uniqueIndex,
  check,
} from 'drizzle-orm/pg-core';
import { relations, sql } from 'drizzle-orm';
import { SHOP_DIVISION_SLUGS } from '@/shop/shop-divisions';
import {
  LISTING_INVENTORY_MODES,
  LISTING_SHIPPING_SIZES,
  LISTING_STATUSES,
} from 'lib/constants/listings';
import { MOVIE_FORMATS } from 'lib/constants/movie-formats';

// ---------- users ----------
export const users = pgTable('users', {
  id: uuid('id').defaultRandom().primaryKey(),
  email: text('email').notNull().unique(),
  passwordHash: text('password_hash').notNull(),
  firstName: text('first_name').notNull(),
  lastName: text('last_name').notNull(),
});

// ---------- orders ----------
export const orders = pgTable(
  'orders',
  {
    id: uuid('id').defaultRandom().primaryKey(),
    customerName: text('customer_name').notNull(),
    orderNumber: text('order_number').notNull().unique(),
    pngFormat: integer('png_format').notNull(),
    repeatCount: integer('repeat_count').notNull(),
    fileUrl: text('file_url').notNull(),
    fileName: text('file_name').notNull(),
    mimeType: text('mime_type').notNull(),
    createdAt: timestamp('created_at').defaultNow().notNull(),
    updatedAt: timestamp('updated_at')
      .defaultNow()
      .$onUpdate(() => new Date())
      .notNull(),
  },
  (table) => [
    check('orders_png_format_check', sql`${table.pngFormat} in (3, 5)`),
    check(
      'orders_repeat_count_check',
      sql`${table.repeatCount} between 1 and 25`,
    ),
  ],
);

// ---------- books ----------
export const books = pgTable(
  'books',
  {
    id: uuid('id').defaultRandom().primaryKey(),
    title: text('title').notNull(),
    author: text('author').notNull(),
    pageCount: integer('page_count'),
    pubYear: integer('pub_year'),
    spineColor: text('spine_color').notNull(),
  },
  (table) => [
    uniqueIndex('books_title_author_unique').on(table.title, table.author),
  ],
);

export const movieFormatEnum = pgEnum('movie_format', MOVIE_FORMATS);

// ---------- movies ----------
export const movies = pgTable(
  'movies',
  {
    id: uuid('id').defaultRandom().primaryKey(),
    title: text('title').notNull(),
    year: integer('year'),
    spineColor: text('spine_color').notNull(),
    movieFormat: movieFormatEnum('movie_format').notNull(),
  },
  (table) => [
    unique('movies_title_format_unique')
      .on(table.title, table.year, table.movieFormat)
      .nullsNotDistinct(),
  ],
);

// ---------- video_games ----------
export const videoGames = pgTable(
  'video_games',
  {
    id: uuid('id').defaultRandom().primaryKey(),
    title: text('title').notNull(),
    year: integer('year'),
    console: text('console').notNull().default(''),
    spineColor: text('spine_color').notNull(),
  },
  (table) => [
    unique('video_games_title_unique')
      .on(table.title, table.year, table.console)
      .nullsNotDistinct(),
  ],
);

// ---------- albums ----------
export const albums = pgTable(
  'albums',
  {
    id: uuid('id').defaultRandom().primaryKey(),
    title: text('title').notNull(),
    artist: text('artist').notNull(),
    releaseDate: date('release_date'),
    spotifyAlbumUri: text('spotify_album_uri'),
    spineColor: text('spine_color').notNull(),
  },
  (table) => [
    uniqueIndex('albums_title_artist_unique').on(table.title, table.artist),
    uniqueIndex('albums_spotify_album_uri_unique')
      .on(table.spotifyAlbumUri)
      .where(sql`${table.spotifyAlbumUri} IS NOT NULL`),
  ],
);

// ---------- media_image_items ----------
export const mediaImageItems = pgTable(
  'media_image_items',
  {
    id: uuid('id').defaultRandom().primaryKey(),
    bookId: uuid('book_id').references(() => books.id, { onDelete: 'cascade' }),
    movieId: uuid('movie_id').references(() => movies.id, {
      onDelete: 'cascade',
    }),
    videoGameId: uuid('video_game_id').references(() => videoGames.id, {
      onDelete: 'cascade',
    }),
    albumId: uuid('album_id').references(() => albums.id, {
      onDelete: 'cascade',
    }),
    path: text('path').notNull(),
    sourceUrl: text('source_url'),
    mimeType: text('mime_type'),
    sizeBytes: integer('size_bytes'),
    sortOrder: integer('sort_order').notNull().default(0),
    isDefault: boolean('is_default').notNull().default(false),
    spineColor: text('spine_color').notNull().default('#ffffff'),
    codeColor: text('code_color'),
    createdAt: timestamp('created_at').defaultNow().notNull(),
    updatedAt: timestamp('updated_at')
      .defaultNow()
      .$onUpdate(() => new Date())
      .notNull(),
  },
  (table) => [
    check(
      'media_image_items_parent_check',
      sql`(
        (${table.bookId} IS NOT NULL)::int +
        (${table.movieId} IS NOT NULL)::int +
        (${table.videoGameId} IS NOT NULL)::int +
        (${table.albumId} IS NOT NULL)::int
      ) = 1`,
    ),
    check(
      'media_image_items_code_color_check',
      sql`${table.albumId} IS NOT NULL OR ${table.codeColor} IS NULL`,
    ),
    index('media_image_items_book_id_idx').on(table.bookId),
    index('media_image_items_movie_id_idx').on(table.movieId),
    index('media_image_items_video_game_id_idx').on(table.videoGameId),
    index('media_image_items_album_id_idx').on(table.albumId),
    index('media_image_items_book_sort_order_idx').on(
      table.bookId,
      table.sortOrder,
    ),
    index('media_image_items_movie_sort_order_idx').on(
      table.movieId,
      table.sortOrder,
    ),
    index('media_image_items_video_game_sort_order_idx').on(
      table.videoGameId,
      table.sortOrder,
    ),
    index('media_image_items_album_sort_order_idx').on(
      table.albumId,
      table.sortOrder,
    ),
    index('media_image_items_book_is_default_idx').on(
      table.bookId,
      table.isDefault,
    ),
    index('media_image_items_movie_is_default_idx').on(
      table.movieId,
      table.isDefault,
    ),
    index('media_image_items_video_game_is_default_idx').on(
      table.videoGameId,
      table.isDefault,
    ),
    index('media_image_items_album_is_default_idx').on(
      table.albumId,
      table.isDefault,
    ),
    uniqueIndex('media_image_items_book_default_unique')
      .on(table.bookId)
      .where(sql`${table.bookId} IS NOT NULL AND ${table.isDefault} = true`),
    uniqueIndex('media_image_items_movie_default_unique')
      .on(table.movieId)
      .where(sql`${table.movieId} IS NOT NULL AND ${table.isDefault} = true`),
    uniqueIndex('media_image_items_video_game_default_unique')
      .on(table.videoGameId)
      .where(
        sql`${table.videoGameId} IS NOT NULL AND ${table.isDefault} = true`,
      ),
    uniqueIndex('media_image_items_album_default_unique')
      .on(table.albumId)
      .where(sql`${table.albumId} IS NOT NULL AND ${table.isDefault} = true`),
  ],
);

// ---------- order_covers ----------
export const orderCovers = pgTable(
  'order_covers',
  {
    id: uuid('id').defaultRandom().primaryKey(),
    orderId: uuid('order_id')
      .notNull()
      .references(() => orders.id, { onDelete: 'cascade' }),
    mediaImageItemId: uuid('media_image_item_id')
      .notNull()
      .references(() => mediaImageItems.id, { onDelete: 'restrict' }),
    position: integer('position').notNull(),
  },
  (table) => [
    unique('order_covers_order_position_unique').on(
      table.orderId,
      table.position,
    ),
    check('order_covers_position_check', sql`${table.position} >= 0`),
    index('order_covers_media_image_item_id_idx').on(table.mediaImageItemId),
  ],
);

// ---------- genres ----------
export const genres = pgTable(
  'genres',
  {
    id: uuid('id').defaultRandom().primaryKey(),
    genre: text('genre').notNull().unique(),
  },
  (table) => [
    uniqueIndex('genres_genre_lower_unique').on(sql`lower(${table.genre})`),
  ],
);

// ---------- genres_books ----------
export const genresBooks = pgTable('genres_books', {
  id: uuid('id').defaultRandom().primaryKey(),
  bookId: uuid('book_id')
    .notNull()
    .references(() => books.id, { onDelete: 'cascade' }),
  genreId: uuid('genre_id')
    .notNull()
    .references(() => genres.id, { onDelete: 'cascade' }),
});

// ---------- customers ----------
export const customers = pgTable('customers', {
  id: uuid('id').defaultRandom().primaryKey(),
  firstName: text('first_name').notNull(),
  lastName: text('last_name').notNull(),
  addressLine1: text('address_line_1').notNull(),
  addressLine2: text('address_line_2'),
  city: text('city').notNull(),
  state: text('state').notNull(),
  postalCode: text('postal_code').notNull(),
  country: text('country').notNull(),
  phone: text('phone'),
  createdAt: timestamp('created_at').defaultNow().notNull(),
  updatedAt: timestamp('updated_at')
    .defaultNow()
    .$onUpdate(() => new Date())
    .notNull(),
});

// ---------- customers_users ----------
export const customersUsers = pgTable(
  'customers_users',
  {
    id: uuid('id').defaultRandom().primaryKey(),
    customerId: uuid('customer_id')
      .notNull()
      .references(() => customers.id, { onDelete: 'cascade' }),
    userId: uuid('user_id')
      .notNull()
      .references(() => users.id, { onDelete: 'cascade' }),
    createdAt: timestamp('created_at').defaultNow().notNull(),
  },
  (table) => [
    uniqueIndex('customers_users_customer_user_unique').on(
      table.customerId,
      table.userId,
    ),
  ],
);

// ---------- google api query usage ----------
export const googleApiQueryUsage = pgTable('google_api_query_usage', {
  id: uuid('id').defaultRandom().primaryKey(),
  date: text('date').notNull().unique(),
  queryCount: integer('query_count').notNull().default(0),
});

// ---------- better-auth ----------

export const user = pgTable('user', {
  id: text('id').primaryKey(),
  name: text('name').notNull(),
  email: text('email').notNull().unique(),
  emailVerified: boolean('email_verified').default(false).notNull(),
  image: text('image'),
  createdAt: timestamp('created_at').defaultNow().notNull(),
  updatedAt: timestamp('updated_at')
    .defaultNow()
    .$onUpdate(() => /* @__PURE__ */ new Date())
    .notNull(),
  role: text('role'),
  banned: boolean('banned').default(false),
  banReason: text('ban_reason'),
  banExpires: timestamp('ban_expires'),
  orderUpdates: boolean('order_updates').default(false).notNull(),
});

export const session = pgTable(
  'session',
  {
    id: text('id').primaryKey(),
    expiresAt: timestamp('expires_at').notNull(),
    token: text('token').notNull().unique(),
    createdAt: timestamp('created_at').defaultNow().notNull(),
    updatedAt: timestamp('updated_at')
      .$onUpdate(() => /* @__PURE__ */ new Date())
      .notNull(),
    ipAddress: text('ip_address'),
    userAgent: text('user_agent'),
    userId: text('user_id')
      .notNull()
      .references(() => user.id, { onDelete: 'cascade' }),
    impersonatedBy: text('impersonated_by'),
  },
  (table) => [index('session_userId_idx').on(table.userId)],
);

export const account = pgTable(
  'account',
  {
    id: text('id').primaryKey(),
    accountId: text('account_id').notNull(),
    providerId: text('provider_id').notNull(),
    userId: text('user_id')
      .notNull()
      .references(() => user.id, { onDelete: 'cascade' }),
    accessToken: text('access_token'),
    refreshToken: text('refresh_token'),
    idToken: text('id_token'),
    accessTokenExpiresAt: timestamp('access_token_expires_at'),
    refreshTokenExpiresAt: timestamp('refresh_token_expires_at'),
    scope: text('scope'),
    password: text('password'),
    createdAt: timestamp('created_at').defaultNow().notNull(),
    updatedAt: timestamp('updated_at')
      .$onUpdate(() => /* @__PURE__ */ new Date())
      .notNull(),
  },
  (table) => [index('account_userId_idx').on(table.userId)],
);

export const verification = pgTable(
  'verification',
  {
    id: text('id').primaryKey(),
    identifier: text('identifier').notNull(),
    value: text('value').notNull(),
    expiresAt: timestamp('expires_at').notNull(),
    createdAt: timestamp('created_at').defaultNow().notNull(),
    updatedAt: timestamp('updated_at')
      .defaultNow()
      .$onUpdate(() => /* @__PURE__ */ new Date())
      .notNull(),
  },
  (table) => [index('verification_identifier_idx').on(table.identifier)],
);

export const userRelations = relations(user, ({ many }) => ({
  sessions: many(session),
  accounts: many(account),
}));

export const sessionRelations = relations(session, ({ one }) => ({
  user: one(user, {
    fields: [session.userId],
    references: [user.id],
  }),
}));

export const accountRelations = relations(account, ({ one }) => ({
  user: one(user, {
    fields: [account.userId],
    references: [user.id],
  }),
}));

export const listingStatusEnum = pgEnum('listing_status', LISTING_STATUSES);
export const listingInventoryModeEnum = pgEnum(
  'listing_inventory_mode',
  LISTING_INVENTORY_MODES,
);
export const listingShippingSizeEnum = pgEnum(
  'listing_shipping_size',
  LISTING_SHIPPING_SIZES,
);
export const shopDivisionEnum = pgEnum('shop_division', SHOP_DIVISION_SLUGS);

export const listings = pgTable(
  'listings',
  {
    id: uuid('id').defaultRandom().primaryKey(),
    slug: text('slug').notNull(),
    title: text('title').notNull(),
    division: shopDivisionEnum('division').notNull(),
    description: text('description').notNull().default(''),
    tags: text('tags').array().notNull().default(sql`'{}'::text[]`),
    status: listingStatusEnum('status').notNull().default('draft'),
    basePriceCents: integer('base_price_cents').notNull(),
    inventoryMode: listingInventoryModeEnum('inventory_mode')
      .notNull()
      .default('made_to_order'),
    stockQuantity: integer('stock_quantity'),
    processingTime: text('processing_time').notNull().default(''),
    shippingSize: listingShippingSizeEnum('shipping_size')
      .notNull()
      .default('small_package'),
    personalizationEnabled: boolean('personalization_enabled')
      .notNull()
      .default(false),
    personalizationInstructions: text('personalization_instructions')
      .notNull()
      .default(''),
    personalizationCharLimit: integer('personalization_char_limit'),
    personalizationRequired: boolean('personalization_required')
      .notNull()
      .default(true),
    createdAt: timestamp('created_at').defaultNow().notNull(),
    updatedAt: timestamp('updated_at')
      .defaultNow()
      .$onUpdate(() => new Date())
      .notNull(),
  },
  (table) => [
    unique('listings_slug_unique').on(table.slug),
    check(
      'listings_base_price_cents_check',
      sql`${table.basePriceCents} >= 0`,
    ),
    check(
      'listings_stock_quantity_check',
      sql`(
        (${table.inventoryMode} = 'made_to_order' AND ${table.stockQuantity} IS NULL)
        OR (
          ${table.inventoryMode} = 'tracked'
          AND ${table.stockQuantity} IS NOT NULL
          AND ${table.stockQuantity} >= 0
        )
      )`,
    ),
    index('listings_division_status_idx').on(table.division, table.status),
    index('listings_updated_at_idx').on(table.updatedAt),
  ],
);

export const listingImages = pgTable(
  'listing_images',
  {
    id: uuid('id').defaultRandom().primaryKey(),
    listingId: uuid('listing_id')
      .notNull()
      .references(() => listings.id, { onDelete: 'cascade' }),
    path: text('path').notNull(),
    altText: text('alt_text').notNull().default(''),
    mimeType: text('mime_type'),
    sizeBytes: integer('size_bytes'),
    sortOrder: integer('sort_order').notNull(),
    createdAt: timestamp('created_at').defaultNow().notNull(),
  },
  (table) => [
    index('listing_images_listing_id_sort_order_idx').on(
      table.listingId,
      table.sortOrder,
    ),
  ],
);

export const listingOptionGroups = pgTable('listing_option_groups', {
  id: uuid('id').defaultRandom().primaryKey(),
  listingId: uuid('listing_id')
    .notNull()
    .references(() => listings.id, { onDelete: 'cascade' }),
  name: text('name').notNull(),
  sortOrder: integer('sort_order').notNull(),
});

export const listingOptionValues = pgTable(
  'listing_option_values',
  {
    id: uuid('id').defaultRandom().primaryKey(),
    groupId: uuid('group_id')
      .notNull()
      .references(() => listingOptionGroups.id, { onDelete: 'cascade' }),
    name: text('name').notNull(),
    priceDeltaCents: integer('price_delta_cents').notNull().default(0),
    sortOrder: integer('sort_order').notNull(),
  },
  (table) => [
    check(
      'listing_option_values_price_delta_cents_check',
      sql`${table.priceDeltaCents} >= 0`,
    ),
  ],
);

export const listingsRelations = relations(listings, ({ many }) => ({
  images: many(listingImages),
  optionGroups: many(listingOptionGroups),
}));

export const listingImagesRelations = relations(listingImages, ({ one }) => ({
  listing: one(listings, {
    fields: [listingImages.listingId],
    references: [listings.id],
  }),
}));

export const listingOptionGroupsRelations = relations(
  listingOptionGroups,
  ({ one, many }) => ({
    listing: one(listings, {
      fields: [listingOptionGroups.listingId],
      references: [listings.id],
    }),
    values: many(listingOptionValues),
  }),
);

export const listingOptionValuesRelations = relations(
  listingOptionValues,
  ({ one }) => ({
    group: one(listingOptionGroups, {
      fields: [listingOptionValues.groupId],
      references: [listingOptionGroups.id],
    }),
  }),
);
