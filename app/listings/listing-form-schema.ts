import { z } from 'zod';
import { SHOP_DIVISION_SLUGS, type ShopDivisionSlug } from '@/shop/shop-divisions';
import {
  LISTING_INVENTORY_MODES,
  LISTING_SHIPPING_SIZES,
  LISTING_STATUSES,
  MAX_LISTING_IMAGES,
  MAX_OPTION_GROUPS,
  MAX_OPTION_VALUES,
  type ListingInventoryMode,
  type ListingShippingSize,
  type ListingStatus,
} from 'lib/constants/listings';
import { formatPriceCents, parsePriceInput } from 'lib/helpers/money';

const PRICE_MESSAGE = 'Enter a price like 28 or 28.50';
const STOCK_MESSAGE = 'Enter a whole number, 0 or more';
const CHAR_LIMIT_MESSAGE = 'Enter a character limit from 1 to 2000';
const WHOLE_NUMBER = /^\d+$/;

const listingImageSchema = z.object({
  id: z.string().optional(),
  url: z.string().url(),
  altText: z.string().max(200),
  mimeType: z.string().nullable().optional(),
  sizeBytes: z.number().int().nonnegative().nullable().optional(),
});

const listingOptionValueSchema = z.object({
  name: z.string().trim().min(1, 'Name the choice'),
  priceDelta: z.string(),
});

const listingOptionGroupSchema = z.object({
  name: z.string().trim().min(1, 'Name the option'),
  values: z
    .array(listingOptionValueSchema)
    .min(1, 'Add at least one choice')
    .max(MAX_OPTION_VALUES),
});

const listingFormObject = z.object({
  title: z.string().trim().min(1, 'Title is required').max(120),
  slug: z
    .string()
    .regex(
      /^[a-z0-9]+(?:-[a-z0-9]+)*$/,
      'Lowercase letters, numbers and dashes',
    )
    .max(80)
    .or(z.literal('')),
  division: z.enum(SHOP_DIVISION_SLUGS),
  description: z.string().max(5000),
  tagsText: z.string(),
  status: z.enum(LISTING_STATUSES),
  basePrice: z.string(),
  inventoryMode: z.enum(LISTING_INVENTORY_MODES),
  stockQuantity: z.string(),
  processingTime: z.string().max(80),
  shippingSize: z.enum(LISTING_SHIPPING_SIZES),
  images: z.array(listingImageSchema).max(MAX_LISTING_IMAGES),
  optionGroups: z.array(listingOptionGroupSchema).max(MAX_OPTION_GROUPS),
  personalization: z.object({
    enabled: z.boolean(),
    instructions: z.string().max(500),
    charLimit: z.string(),
    required: z.boolean(),
  }),
});

function refineListingForm(
  form: z.infer<typeof listingFormObject>,
  ctx: z.RefinementCtx,
) {
  if (parsePriceInput(form.basePrice) === null) {
    ctx.addIssue({
      code: 'custom',
      path: ['basePrice'],
      message: PRICE_MESSAGE,
    });
  }

  if (
    form.inventoryMode === 'tracked' &&
    !WHOLE_NUMBER.test(form.stockQuantity.trim())
  ) {
    ctx.addIssue({
      code: 'custom',
      path: ['stockQuantity'],
      message: STOCK_MESSAGE,
    });
  }

  if (form.status === 'active' && form.images.length === 0) {
    ctx.addIssue({
      code: 'custom',
      path: ['images'],
      message: 'Add at least one photo before making this listing active.',
    });
  }

  const groupNames = new Set<string>();
  form.optionGroups.forEach((group, groupIndex) => {
    if (groupNames.has(group.name)) {
      ctx.addIssue({
        code: 'custom',
        path: ['optionGroups', groupIndex, 'name'],
        message: 'That option is already on this listing',
      });
    }
    groupNames.add(group.name);

    const choiceNames = new Set<string>();
    group.values.forEach((value, valueIndex) => {
      if (choiceNames.has(value.name)) {
        ctx.addIssue({
          code: 'custom',
          path: ['optionGroups', groupIndex, 'values', valueIndex, 'name'],
          message: 'That choice is already in this option',
        });
      }
      choiceNames.add(value.name);

      if (
        value.priceDelta.trim() !== '' &&
        parsePriceInput(value.priceDelta) === null
      ) {
        ctx.addIssue({
          code: 'custom',
          path: ['optionGroups', groupIndex, 'values', valueIndex, 'priceDelta'],
          message: PRICE_MESSAGE,
        });
      }
    });
  });

  if (!form.personalization.enabled) {
    return;
  }

  if (form.personalization.instructions.trim() === '') {
    ctx.addIssue({
      code: 'custom',
      path: ['personalization', 'instructions'],
      message: 'Add instructions for the buyer',
    });
  }

  const charLimit = Number(form.personalization.charLimit);
  if (
    !WHOLE_NUMBER.test(form.personalization.charLimit.trim()) ||
    charLimit < 1 ||
    charLimit > 2000
  ) {
    ctx.addIssue({
      code: 'custom',
      path: ['personalization', 'charLimit'],
      message: CHAR_LIMIT_MESSAGE,
    });
  }
}

export const listingFormSchema = listingFormObject.superRefine(refineListingForm);

export type ListingFormValues = z.infer<typeof listingFormSchema>;

export type ListingImageRecord = {
  id: string;
  path: string;
  altText: string;
  mimeType: string | null;
  sizeBytes: number | null;
  sortOrder: number;
};

export type ListingOptionGroupRecord = {
  name: string;
  sortOrder: number;
  values: {
    name: string;
    priceDeltaCents: number;
    sortOrder: number;
  }[];
};

export type ListingRecord = {
  title: string;
  slug: string;
  division: ShopDivisionSlug;
  description: string;
  tags: string[];
  status: ListingStatus;
  basePriceCents: number;
  inventoryMode: ListingInventoryMode;
  stockQuantity: number | null;
  processingTime: string;
  shippingSize: ListingShippingSize;
  personalizationEnabled: boolean;
  personalizationInstructions: string;
  personalizationCharLimit: number | null;
  personalizationRequired: boolean;
  images: ListingImageRecord[];
  optionGroups: ListingOptionGroupRecord[];
};

export type ListingWriteInput = {
  title: string;
  slug: string;
  division: ShopDivisionSlug;
  description: string;
  tags: string[];
  status: ListingStatus;
  basePriceCents: number;
  inventoryMode: ListingInventoryMode;
  stockQuantity: number | null;
  processingTime: string;
  shippingSize: ListingShippingSize;
  images: {
    id?: string;
    url: string;
    altText: string;
    mimeType: string | null;
    sizeBytes: number | null;
  }[];
  optionGroups: {
    name: string;
    values: { name: string; priceDeltaCents: number }[];
  }[];
  personalization: {
    enabled: boolean;
    instructions: string;
    charLimit: number | null;
    required: boolean;
  };
};

function priceInputFromCents(cents: number) {
  return formatPriceCents(cents).replace(/[$,]/g, '');
}

function centsFromPriceInput(text: string) {
  const cents = text.trim() === '' ? 0 : parsePriceInput(text);
  if (cents === null) {
    throw new Error(PRICE_MESSAGE);
  }
  return cents;
}

function tagsFromText(tagsText: string) {
  const tags: string[] = [];
  const seen = new Set<string>();
  for (const part of tagsText.split(',')) {
    const tag = part.trim().toLowerCase();
    if (!tag || seen.has(tag)) {
      continue;
    }
    seen.add(tag);
    tags.push(tag);
  }
  return tags;
}

export function toListingFormValues(listing: ListingRecord): ListingFormValues {
  return {
    title: listing.title,
    slug: listing.slug,
    division: listing.division,
    description: listing.description,
    tagsText: listing.tags.join(', '),
    status: listing.status,
    basePrice: priceInputFromCents(listing.basePriceCents),
    inventoryMode: listing.inventoryMode,
    stockQuantity:
      listing.stockQuantity === null ? '' : String(listing.stockQuantity),
    processingTime: listing.processingTime,
    shippingSize: listing.shippingSize,
    images: listing.images
      .toSorted((left, right) => left.sortOrder - right.sortOrder)
      .map((image) => ({
        id: image.id,
        url: image.path,
        altText: image.altText,
        mimeType: image.mimeType,
        sizeBytes: image.sizeBytes,
      })),
    optionGroups: listing.optionGroups
      .toSorted((left, right) => left.sortOrder - right.sortOrder)
      .map((group) => ({
        name: group.name,
        values: group.values
          .toSorted((left, right) => left.sortOrder - right.sortOrder)
          .map((value) => ({
            name: value.name,
            priceDelta:
              value.priceDeltaCents === 0
                ? ''
                : priceInputFromCents(value.priceDeltaCents),
          })),
      })),
    personalization: {
      enabled: listing.personalizationEnabled,
      instructions: listing.personalizationInstructions,
      charLimit:
        listing.personalizationCharLimit === null
          ? ''
          : String(listing.personalizationCharLimit),
      required: listing.personalizationRequired,
    },
  };
}

export function toListingWriteInput(form: ListingFormValues): ListingWriteInput {
  return {
    title: form.title,
    slug: form.slug,
    division: form.division,
    description: form.description,
    tags: tagsFromText(form.tagsText),
    status: form.status,
    basePriceCents: centsFromPriceInput(form.basePrice),
    inventoryMode: form.inventoryMode,
    stockQuantity:
      form.inventoryMode === 'tracked' ? Number(form.stockQuantity) : null,
    processingTime: form.processingTime,
    shippingSize: form.shippingSize,
    images: form.images.map((image) => ({
      ...(image.id ? { id: image.id } : {}),
      url: image.url,
      altText: image.altText,
      mimeType: image.mimeType ?? null,
      sizeBytes: image.sizeBytes ?? null,
    })),
    optionGroups: form.optionGroups.map((group) => ({
      name: group.name,
      values: group.values.map((value) => ({
        name: value.name,
        priceDeltaCents: centsFromPriceInput(value.priceDelta),
      })),
    })),
    personalization: {
      enabled: form.personalization.enabled,
      instructions: form.personalization.instructions.trim(),
      charLimit: form.personalization.enabled
        ? Number(form.personalization.charLimit)
        : null,
      required: form.personalization.required,
    },
  };
}
