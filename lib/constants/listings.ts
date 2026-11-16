export const LISTING_STATUSES = ['draft', 'active', 'hidden'] as const;
export type ListingStatus = (typeof LISTING_STATUSES)[number];

export const LISTING_INVENTORY_MODES = ['made_to_order', 'tracked'] as const;
export type ListingInventoryMode = (typeof LISTING_INVENTORY_MODES)[number];

export const LISTING_SHIPPING_SIZES = [
  'letter',
  'small_package',
  'large_package',
] as const;
export type ListingShippingSize = (typeof LISTING_SHIPPING_SIZES)[number];

export const LISTING_STATUS_LABELS = {
  draft: 'Draft',
  active: 'Active',
  hidden: 'Hidden',
} as const satisfies Record<ListingStatus, string>;

export const LISTING_INVENTORY_MODE_LABELS = {
  made_to_order: 'Made to order',
  tracked: 'Track stock',
} as const satisfies Record<ListingInventoryMode, string>;

export const LISTING_SHIPPING_SIZE_LABELS = {
  letter: 'Letter',
  small_package: 'Small package',
  large_package: 'Large package',
} as const satisfies Record<ListingShippingSize, string>;

export const LISTING_SHIPPING_SIZE_HELP = {
  letter: 'Flat items: stickers, bookmarks',
  small_package: 'Ornaments, miniatures, earrings',
  large_package: '3D prints and bigger pieces',
} as const satisfies Record<ListingShippingSize, string>;

export const MAX_LISTING_IMAGES = 10;
export const MAX_OPTION_GROUPS = 3;
export const MAX_OPTION_VALUES = 20;
export const LOW_STOCK_THRESHOLD = 3;
