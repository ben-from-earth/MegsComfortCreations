import {
  cartSubtotalCents,
  lineTotalCents,
  mergeKey,
  unitPriceCents,
} from 'lib/cart/cart-pricing';

describe('cart pricing', () => {
  test('unit price is the base plus selected deltas', () => {
    expect(unitPriceCents(3400, [])).toBe(3400);
    expect(unitPriceCents(3400, [600, 200])).toBe(4200);
  });

  test('line total is unit price times quantity', () => {
    expect(lineTotalCents({ unitPriceCents: 4200, quantity: 2 })).toBe(8400);
  });

  test('subtotal sums line totals', () => {
    expect(
      cartSubtotalCents([
        { unitPriceCents: 4200, quantity: 2 },
        { unitPriceCents: 1500, quantity: 1 },
      ]),
    ).toBe(9900);
    expect(cartSubtotalCents([])).toBe(0);
  });

  test('merge key ignores option order and skips personalized lines', () => {
    const plain = {
      listingId: 'listing-1',
      optionValueIds: ['size-medium', 'bow-gold'],
      personalization: null,
    };

    expect(mergeKey(plain)).toBe(mergeKey({
      ...plain,
      optionValueIds: ['bow-gold', 'size-medium'],
    }));
    expect(mergeKey({ ...plain, optionValueIds: ['size-small'] })).not.toBe(
      mergeKey(plain),
    );
    expect(mergeKey({ ...plain, listingId: 'listing-2' })).not.toBe(
      mergeKey(plain),
    );
    expect(mergeKey({ ...plain, personalization: 'The Hobbit' })).toBeNull();
    expect(mergeKey({ ...plain, personalization: '' })).toBeNull();
  });
});
