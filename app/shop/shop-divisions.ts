const BLURB_COMING_SOON = 'More about this collection is coming soon.';
const CARE_COMING_SOON = 'Care notes for this collection are coming soon.';

export const SHOP_PACKAGING_LINE = 'Gift-wrapped in a padded box.';

export const SHOP_DIVISIONS = [
  {
    slug: 'custom-ornaments',
    label: 'Custom Ornaments',
    banner: { color: '#f6a27e' },
    blurb: BLURB_COMING_SOON,
    care: CARE_COMING_SOON,
  },
  {
    slug: 'stickers',
    label: 'Stickers',
    banner: { paperSrc: '/home/paper-orange.png' },
    blurb: BLURB_COMING_SOON,
    care: CARE_COMING_SOON,
  },
  {
    slug: 'bookmarks',
    label: 'Bookmarks',
    banner: { paperSrc: '/home/paper-pink.png' },
    blurb:
      'Hand-painted, laminated and tasseled. Made to keep your place in the stories you love.',
    care: CARE_COMING_SOON,
  },
  {
    slug: 'miniatures',
    label: 'Miniatures',
    banner: { paperSrc: '/home/paper-sage.png' },
    blurb: BLURB_COMING_SOON,
    care: CARE_COMING_SOON,
  },
  {
    slug: '3d-printing',
    label: '3D Printing',
    banner: { paperSrc: '/home/paper-red.png' },
    blurb: BLURB_COMING_SOON,
    care: CARE_COMING_SOON,
  },
  {
    slug: 'earrings',
    label: 'Earrings',
    banner: { paperSrc: '/home/paper-green.png' },
    blurb: BLURB_COMING_SOON,
    care: CARE_COMING_SOON,
  },
] as const;

export type ShopDivision = (typeof SHOP_DIVISIONS)[number];
export type ShopDivisionSlug = ShopDivision['slug'];

// `.map` widens the slugs to `string[]`. pgEnum needs a non-empty tuple.
export const SHOP_DIVISION_SLUGS = SHOP_DIVISIONS.map(({ slug }) => slug) as [
  ShopDivisionSlug,
  ...ShopDivisionSlug[],
];
