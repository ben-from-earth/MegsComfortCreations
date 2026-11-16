import {
  listingFormSchema,
  toListingFormValues,
  toListingWriteInput,
  type ListingFormValues,
  type ListingRecord,
} from '@/listings/listing-form-schema';

function listingForm(
  overrides: Partial<ListingFormValues> = {},
): ListingFormValues {
  return {
    title: 'Custom Book Ornament',
    slug: 'custom-book-ornament',
    division: 'custom-ornaments',
    description: 'A small ornament.',
    tagsText: 'ornament, gift',
    status: 'draft',
    basePrice: '28',
    inventoryMode: 'made_to_order',
    stockQuantity: '',
    processingTime: 'Ships in 1–2 weeks',
    shippingSize: 'small_package',
    images: [],
    optionGroups: [],
    personalization: {
      enabled: false,
      instructions: '',
      charLimit: '',
      required: true,
    },
    ...overrides,
  };
}

function issue(
  result: ReturnType<typeof listingFormSchema.safeParse>,
  path: string,
) {
  if (result.success) {
    return undefined;
  }
  return result.error.issues.find((entry) => entry.path.join('.') === path);
}

describe('listingFormSchema', () => {
  test('requires a whole stock count when stock is tracked', () => {
    const missing = listingFormSchema.safeParse(
      listingForm({ inventoryMode: 'tracked', stockQuantity: '' }),
    );
    const fraction = listingFormSchema.safeParse(
      listingForm({ inventoryMode: 'tracked', stockQuantity: '1.5' }),
    );
    const zero = listingFormSchema.safeParse(
      listingForm({ inventoryMode: 'tracked', stockQuantity: '0' }),
    );

    expect(issue(missing, 'stockQuantity')?.message).toBe(
      'Enter a whole number, 0 or more',
    );
    expect(issue(fraction, 'stockQuantity')?.message).toBe(
      'Enter a whole number, 0 or more',
    );
    expect(zero.success).toBe(true);
  });

  test('requires instructions and a character limit when personalization is on', () => {
    const result = listingFormSchema.safeParse(
      listingForm({
        personalization: {
          enabled: true,
          instructions: '   ',
          charLimit: '0',
          required: true,
        },
      }),
    );

    expect(issue(result, 'personalization.instructions')?.message).toBe(
      'Add instructions for the buyer',
    );
    expect(issue(result, 'personalization.charLimit')?.message).toBe(
      'Enter a character limit from 1 to 2000',
    );
  });

  test('requires a photo only when the listing is active', () => {
    const active = listingFormSchema.safeParse(
      listingForm({ status: 'active', images: [] }),
    );
    const draft = listingFormSchema.safeParse(
      listingForm({ status: 'draft', images: [] }),
    );

    expect(issue(active, 'images')?.message).toBe(
      'Add at least one photo before making this listing active.',
    );
    expect(draft.success).toBe(true);
  });

  test('rejects duplicate option and choice names', () => {
    const result = listingFormSchema.safeParse(
      listingForm({
        optionGroups: [
          {
            name: 'Size',
            values: [
              { name: 'Small', priceDelta: '' },
              { name: 'Small', priceDelta: '' },
            ],
          },
          {
            name: 'Size',
            values: [{ name: 'Gold', priceDelta: '' }],
          },
        ],
      }),
    );

    expect(issue(result, 'optionGroups.1.name')?.message).toBe(
      'That option is already on this listing',
    );
    expect(issue(result, 'optionGroups.0.values.1.name')?.message).toBe(
      'That choice is already in this option',
    );
  });

  test('accepts an empty slug and rejects a malformed one', () => {
    expect(listingFormSchema.safeParse(listingForm({ slug: '' })).success).toBe(
      true,
    );
    expect(
      listingFormSchema.safeParse(listingForm({ slug: 'Custom Ornament' }))
        .success,
    ).toBe(false);
  });

  test.each(['-1', 'abc', '28.555'])('rejects the price %p', (basePrice) => {
    const result = listingFormSchema.safeParse(listingForm({ basePrice }));
    expect(issue(result, 'basePrice')?.message).toBe(
      'Enter a price like 28 or 28.50',
    );
  });
});

describe('listing form round-trip', () => {
  test('keeps cents, tags, nulls, and image fields', () => {
    const listing: ListingRecord = {
      title: 'Custom Book Ornament',
      slug: 'custom-book-ornament',
      division: 'custom-ornaments',
      description: 'Line one\nLine two',
      tags: ['ornament', 'gift'],
      status: 'active',
      basePriceCents: 2800,
      inventoryMode: 'tracked',
      stockQuantity: 0,
      processingTime: 'Ships in 1–2 weeks',
      shippingSize: 'small_package',
      personalizationEnabled: false,
      personalizationInstructions: '',
      personalizationCharLimit: null,
      personalizationRequired: true,
      images: [
        {
          id: 'later',
          path: 'https://cdn.example/later.jpg',
          altText: 'Second photo',
          mimeType: 'image/png',
          sizeBytes: 2400,
          sortOrder: 1,
        },
        {
          id: 'cover',
          path: 'https://cdn.example/cover.jpg',
          altText: '',
          mimeType: null,
          sizeBytes: null,
          sortOrder: 0,
        },
      ],
      optionGroups: [
        {
          name: 'Bow color',
          sortOrder: 1,
          values: [
            { name: 'Gold', priceDeltaCents: 150, sortOrder: 0 },
            { name: 'Red', priceDeltaCents: 0, sortOrder: 1 },
          ],
        },
        {
          name: 'Size',
          sortOrder: 0,
          values: [{ name: 'Small', priceDeltaCents: 0, sortOrder: 0 }],
        },
      ],
    };

    const form = toListingFormValues(listing);
    form.tagsText = 'Ornament, ornament, Gift';
    const parsed = listingFormSchema.parse(form);
    const written = toListingWriteInput(parsed);

    expect(written.basePriceCents).toBe(2800);
    expect(written.tags).toEqual(['ornament', 'gift']);
    expect(written.stockQuantity).toBe(0);
    expect(written.personalization.charLimit).toBeNull();
    expect(written.description).toBe('Line one\nLine two');
    expect(written.images).toEqual([
      {
        id: 'cover',
        url: 'https://cdn.example/cover.jpg',
        altText: '',
        mimeType: null,
        sizeBytes: null,
      },
      {
        id: 'later',
        url: 'https://cdn.example/later.jpg',
        altText: 'Second photo',
        mimeType: 'image/png',
        sizeBytes: 2400,
      },
    ]);
    expect(written.optionGroups).toEqual([
      { name: 'Size', values: [{ name: 'Small', priceDeltaCents: 0 }] },
      {
        name: 'Bow color',
        values: [
          { name: 'Gold', priceDeltaCents: 150 },
          { name: 'Red', priceDeltaCents: 0 },
        ],
      },
    ]);
  });

  test('writes null stock for a made-to-order listing', () => {
    const listing: ListingRecord = {
      title: 'Sticker sheet',
      slug: 'sticker-sheet',
      division: 'stickers',
      description: '',
      tags: [],
      status: 'draft',
      basePriceCents: 0,
      inventoryMode: 'made_to_order',
      stockQuantity: null,
      processingTime: '',
      shippingSize: 'letter',
      personalizationEnabled: true,
      personalizationInstructions: 'Add a name',
      personalizationCharLimit: 600,
      personalizationRequired: false,
      images: [],
      optionGroups: [],
    };

    const written = toListingWriteInput(
      listingFormSchema.parse(toListingFormValues(listing)),
    );

    expect(written.basePriceCents).toBe(0);
    expect(written.stockQuantity).toBeNull();
    expect(written.tags).toEqual([]);
    expect(written.personalization).toEqual({
      enabled: true,
      instructions: 'Add a name',
      charLimit: 600,
      required: false,
    });
  });
});
