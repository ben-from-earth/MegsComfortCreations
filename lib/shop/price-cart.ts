import type { ShopDivisionSlug } from '@/shop/shop-divisions';
import type { CartPriceLine, PriceCartResult } from 'lib/cart/cart-types';
import { isCartLineBlocked } from 'lib/cart/cart-reducer';
import { cartSubtotalCents, unitPriceCents } from 'lib/cart/cart-pricing';
import {
  MADE_TO_ORDER_MAX_QUANTITY,
  type ListingInventoryMode,
  type ListingStatus,
} from 'lib/constants/listings';

const OPTION_HELP_SEPARATOR = ' · ';

export type PriceCartRequestLine = {
  lineId: string;
  listingId: string;
  optionValueIds: readonly string[];
  personalization: string | null;
  quantity: number;
  unitPriceCents: number;
  title: string;
  slug: string;
  division: ShopDivisionSlug;
  coverUrl: string | null;
  optionLabels: readonly string[];
};

export type PriceCartListing = {
  id: string;
  slug: string;
  division: ShopDivisionSlug;
  title: string;
  status: ListingStatus;
  basePriceCents: number;
  inventoryMode: ListingInventoryMode;
  stockQuantity: number | null;
  personalizationEnabled: boolean;
  personalizationRequired: boolean;
  personalizationCharLimit: number | null;
  coverUrl: string | null;
  optionGroups: {
    id: string;
    name: string;
    sortOrder: number;
    values: {
      id: string;
      name: string;
      priceDeltaCents: number;
      sortOrder: number;
    }[];
  }[];
};

type OptionChoice = {
  groupId: string;
  groupName: string;
  groupSort: number;
  name: string;
  priceDeltaCents: number;
};

function choiceLabel(name: string) {
  const [label] = name.split(OPTION_HELP_SEPARATOR);
  return label ?? name;
}

function listingMaxQty(listing: PriceCartListing) {
  if (listing.inventoryMode === 'made_to_order') return MADE_TO_ORDER_MAX_QUANTITY;
  return listing.stockQuantity ?? 0;
}

function personalizationBlocks(
  listing: PriceCartListing,
  personalization: string | null,
) {
  if (!listing.personalizationEnabled) return false;
  const text = personalization?.trim() ?? '';
  if (listing.personalizationRequired && text.length === 0) return true;
  return (
    listing.personalizationCharLimit !== null &&
    text.length > listing.personalizationCharLimit
  );
}

type SelectedOptions = {
  deltas: number[];
  optionLabels: string[];
};

function selectedOptions(
  listing: PriceCartListing,
  optionValueIds: readonly string[],
): SelectedOptions | null {
  const valueById = new Map<string, OptionChoice>();
  for (const group of listing.optionGroups) {
    for (const value of group.values) {
      valueById.set(value.id, {
        groupId: group.id,
        groupName: group.name,
        groupSort: group.sortOrder,
        name: value.name,
        priceDeltaCents: value.priceDeltaCents,
      });
    }
  }

  const chosen: OptionChoice[] = [];
  const seenGroups = new Set<string>();
  for (const optionValueId of optionValueIds) {
    const value = valueById.get(optionValueId);
    if (!value || seenGroups.has(value.groupId)) return null;
    seenGroups.add(value.groupId);
    chosen.push(value);
  }
  if (seenGroups.size !== listing.optionGroups.length) return null;

  const ordered = chosen.toSorted((a, b) => a.groupSort - b.groupSort);
  return {
    deltas: ordered.map((value) => value.priceDeltaCents),
    optionLabels: ordered.map(
      (value) => `${value.groupName}: ${choiceLabel(value.name)}`,
    ),
  };
}

function unavailableLine(
  line: PriceCartRequestLine,
  listing: PriceCartListing | undefined,
): CartPriceLine {
  return {
    lineId: line.lineId,
    status: 'unavailable',
    title: listing?.title ?? line.title,
    slug: listing?.slug ?? line.slug,
    division: listing?.division ?? line.division,
    coverUrl: listing?.coverUrl ?? line.coverUrl,
    optionLabels: [...line.optionLabels],
    unitPriceCents: line.unitPriceCents,
    quantity: line.quantity,
    maxQty: listing ? listingMaxQty(listing) : 0,
  };
}

function priceLine(
  line: PriceCartRequestLine,
  listing: PriceCartListing | undefined,
): CartPriceLine {
  if (!listing || listing.status !== 'active') {
    return unavailableLine(line, listing);
  }

  const options = selectedOptions(listing, line.optionValueIds);
  const cap = listingMaxQty(listing);
  const quantity = Math.min(Math.max(line.quantity, 0), cap);
  const soldOut =
    listing.inventoryMode === 'tracked' && listing.stockQuantity === 0;
  let status: CartPriceLine['status'] = 'ok';
  if (!options || personalizationBlocks(listing, line.personalization)) {
    status = 'options_changed';
  } else if (soldOut) {
    status = 'sold_out';
  } else if (line.quantity > cap) {
    status = 'qty_reduced';
  } else if (
    unitPriceCents(listing.basePriceCents, options.deltas) !==
    line.unitPriceCents
  ) {
    status = 'price_changed';
  }

  return {
    lineId: line.lineId,
    status,
    title: listing.title,
    slug: listing.slug,
    division: listing.division,
    coverUrl: listing.coverUrl,
    optionLabels: options?.optionLabels ?? [...line.optionLabels],
    unitPriceCents: options
      ? unitPriceCents(listing.basePriceCents, options.deltas)
      : line.unitPriceCents,
    quantity,
    maxQty: cap,
  };
}

export function priceCartLines(
  lines: readonly PriceCartRequestLine[],
  listings: readonly PriceCartListing[],
): PriceCartResult {
  const listingById = new Map(listings.map((listing) => [listing.id, listing]));
  const priced = lines.map((line) => priceLine(line, listingById.get(line.listingId)));
  return {
    lines: priced,
    subtotalCents: cartSubtotalCents(
      priced.filter((line) => !isCartLineBlocked(line.status)),
    ),
  };
}
