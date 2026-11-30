import type { ShopDivisionSlug } from '@/shop/shop-divisions';

export type CartLine = {
  lineId: string;
  listingId: string;
  slug: string;
  division: ShopDivisionSlug;
  title: string;
  coverUrl: string | null;
  optionValueIds: string[];
  optionLabels: string[];
  personalization: string | null;
  quantity: number;
  unitPriceCents: number;
  addedAt: string;
};

export type CartState = { version: 1; lines: CartLine[] };

export const CART_LINE_STATUSES = [
  'ok',
  'price_changed',
  'qty_reduced',
  'sold_out',
  'unavailable',
  'options_changed',
] as const;

export type CartLineStatus = (typeof CART_LINE_STATUSES)[number];

export type CartPriceLine = {
  lineId: string;
  status: CartLineStatus;
  title: string;
  slug: string;
  division: ShopDivisionSlug;
  coverUrl: string | null;
  optionLabels: string[];
  unitPriceCents: number;
  quantity: number;
  maxQty: number;
};

export type PriceCartResult = {
  lines: CartPriceLine[];
  subtotalCents: number;
};
