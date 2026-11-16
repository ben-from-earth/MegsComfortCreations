export const SHOP_DIVISIONS = [
  { slug: 'custom-ornaments', label: 'Custom Ornaments' },
  { slug: 'stickers', label: 'Stickers' },
  { slug: 'bookmarks', label: 'Bookmarks' },
  { slug: 'miniatures', label: 'Miniatures' },
  { slug: '3d-printing', label: '3D Printing' },
  { slug: 'earrings', label: 'Earrings' },
] as const;

export type ShopDivisionSlug = (typeof SHOP_DIVISIONS)[number]['slug'];

// `.map` widens the slugs to `string[]`. pgEnum needs a non-empty tuple.
export const SHOP_DIVISION_SLUGS = SHOP_DIVISIONS.map(({ slug }) => slug) as [
  ShopDivisionSlug,
  ...ShopDivisionSlug[],
];

