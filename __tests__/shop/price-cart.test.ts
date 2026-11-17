import { priceCartLines, type PriceCartListing, type PriceCartRequestLine } from 'lib/shop/price-cart';

const UNIT_PRICE_CENTS = 3000;

function listing(overrides: Partial<PriceCartListing> = {}): PriceCartListing {
  return {
    id: 'listing-1',
    slug: 'custom-book-ornament',
    division: 'custom-ornaments',
    title: 'Custom Book Ornament',
    status: 'active',
    basePriceCents: 2800,
    inventoryMode: 'made_to_order',
    stockQuantity: null,
    personalizationEnabled: false,
    personalizationRequired: true,
    personalizationCharLimit: 40,
    coverUrl: '/cover.jpg',
    optionGroups: [
      {
        id: 'group-size',
        name: 'Size',
        sortOrder: 0,
        values: [
          {
            id: 'size-small',
            name: 'Small · up to 4 books',
            priceDeltaCents: 0,
            sortOrder: 0,
          },
        ],
      },
      {
        id: 'group-bow',
        name: 'Bow color',
        sortOrder: 1,
        values: [
          {
            id: 'bow-gold',
            name: 'Antique gold',
            priceDeltaCents: 200,
            sortOrder: 0,
          },
        ],
      },
    ],
    ...overrides,
  };
}

function requestLine(
  overrides: Partial<PriceCartRequestLine> = {},
): PriceCartRequestLine {
  return {
    lineId: 'line-1',
    listingId: 'listing-1',
    optionValueIds: ['bow-gold', 'size-small'],
    personalization: null,
    quantity: 1,
    unitPriceCents: UNIT_PRICE_CENTS,
    title: 'Old title',
    slug: 'old-slug',
    division: 'bookmarks',
    coverUrl: '/old.jpg',
    optionLabels: ['old'],
    ...overrides,
  };
}

describe('priceCartLines', () => {
  test('an active listing is ok at the current price', () => {
    const result = priceCartLines([requestLine()], [listing()]);

    expect(result.lines[0]).toMatchObject({
      status: 'ok',
      title: 'Custom Book Ornament',
      slug: 'custom-book-ornament',
      division: 'custom-ornaments',
      coverUrl: '/cover.jpg',
      optionLabels: ['Size: Small', 'Bow color: Antique gold'],
      unitPriceCents: UNIT_PRICE_CENTS,
      quantity: 1,
      maxQty: 10,
    });
    expect(result.subtotalCents).toBe(UNIT_PRICE_CENTS);
  });

  test('a missing, draft, or hidden listing is unavailable', () => {
    const result = priceCartLines(
      [
        requestLine({ lineId: 'missing', listingId: 'gone' }),
        requestLine({ lineId: 'draft' }),
        requestLine({ lineId: 'hidden', listingId: 'listing-2' }),
      ],
      [
        listing({ status: 'draft' }),
        listing({ id: 'listing-2', status: 'hidden', title: 'Hidden ornament' }),
      ],
    );

    expect(result.lines.map((line) => [line.lineId, line.status, line.title])).toEqual([
      ['missing', 'unavailable', 'Old title'],
      ['draft', 'unavailable', 'Custom Book Ornament'],
      ['hidden', 'unavailable', 'Hidden ornament'],
    ]);
    expect(result.subtotalCents).toBe(0);
  });

  test('bad options or personalization are options_changed', () => {
    const result = priceCartLines(
      [
        requestLine({
          lineId: 'unknown',
          optionValueIds: ['size-small', 'missing'],
        }),
        requestLine({ lineId: 'missing-group', optionValueIds: ['size-small'] }),
        requestLine({ lineId: 'empty', personalization: '   ' }),
        requestLine({ lineId: 'too-long', personalization: 'x'.repeat(41) }),
        requestLine({
          lineId: 'optional',
          listingId: 'listing-optional',
          personalization: null,
        }),
        requestLine({ lineId: 'disabled', listingId: 'listing-disabled' }),
      ],
      [
        listing({ personalizationEnabled: true }),
        listing({
          id: 'listing-optional',
          personalizationEnabled: true,
          personalizationRequired: false,
        }),
        listing({
          id: 'listing-disabled',
          personalizationEnabled: false,
          personalizationRequired: true,
        }),
      ],
    );

    expect(result.lines.find((line) => line.lineId === 'unknown')?.status).toBe(
      'options_changed',
    );
    expect(
      result.lines.find((line) => line.lineId === 'missing-group')?.status,
    ).toBe('options_changed');
    expect(result.lines.find((line) => line.lineId === 'empty')?.status).toBe(
      'options_changed',
    );
    expect(result.lines.find((line) => line.lineId === 'too-long')?.status).toBe(
      'options_changed',
    );
    expect(result.lines.find((line) => line.lineId === 'optional')?.status).toBe(
      'ok',
    );
    expect(result.lines.find((line) => line.lineId === 'disabled')?.status).toBe(
      'ok',
    );
    expect(result.subtotalCents).toBe(UNIT_PRICE_CENTS * 2);
  });

  test('tracked stock of zero is sold out and stays out of the subtotal', () => {
    const result = priceCartLines(
      [
        requestLine({
          lineId: 'gone',
          quantity: 4,
          unitPriceCents: 100,
        }),
        requestLine({ lineId: 'kept', listingId: 'listing-2' }),
      ],
      [
        listing({ inventoryMode: 'tracked', stockQuantity: 0 }),
        listing({ id: 'listing-2' }),
      ],
    );
    const soldOut = result.lines[0];

    expect(soldOut).toMatchObject({
      status: 'sold_out',
      quantity: 0,
      maxQty: 0,
      unitPriceCents: UNIT_PRICE_CENTS,
    });
    expect(result.subtotalCents).toBe(UNIT_PRICE_CENTS);
  });

  test('quantity above the cap is reduced and still counted', () => {
    const result = priceCartLines(
      [
        requestLine({ lineId: 'made', quantity: 12 }),
        requestLine({ lineId: 'tracked', listingId: 'listing-2', quantity: 6 }),
      ],
      [
        listing(),
        listing({ id: 'listing-2', inventoryMode: 'tracked', stockQuantity: 4 }),
      ],
    );

    expect(result.lines[0]).toMatchObject({
      status: 'qty_reduced',
      quantity: 10,
      maxQty: 10,
    });
    expect(result.lines[1]).toMatchObject({
      status: 'qty_reduced',
      quantity: 4,
      maxQty: 4,
    });
    expect(result.subtotalCents).toBe(UNIT_PRICE_CENTS * 14);
  });

  test('a different unit price is price_changed', () => {
    const result = priceCartLines(
      [requestLine({ unitPriceCents: 1000, quantity: 2 })],
      [listing()],
    );

    expect(result.lines[0]).toMatchObject({
      status: 'price_changed',
      unitPriceCents: UNIT_PRICE_CENTS,
      quantity: 2,
    });
    expect(result.subtotalCents).toBe(UNIT_PRICE_CENTS * 2);
  });

  test('a stronger status wins when several apply', () => {
    const result = priceCartLines(
      [
        requestLine({
          lineId: 'hidden',
          listingId: 'listing-hidden',
          optionValueIds: [],
          quantity: 20,
          unitPriceCents: 1,
        }),
        requestLine({
          lineId: 'sold-options',
          listingId: 'listing-sold',
          optionValueIds: [],
          quantity: 20,
          unitPriceCents: 1,
        }),
        requestLine({
          lineId: 'sold-price',
          listingId: 'listing-sold-price',
          quantity: 20,
          unitPriceCents: 1,
        }),
      ],
      [
        listing({ id: 'listing-hidden', status: 'hidden' }),
        listing({
          id: 'listing-sold',
          inventoryMode: 'tracked',
          stockQuantity: 0,
        }),
        listing({
          id: 'listing-sold-price',
          inventoryMode: 'tracked',
          stockQuantity: 0,
        }),
      ],
    );

    expect(result.lines.map((line) => line.status)).toEqual([
      'unavailable',
      'options_changed',
      'sold_out',
    ]);
    expect(result.subtotalCents).toBe(0);
  });
});
