import {
  cartReducer,
  cartStateSubtotal,
  initialCartState,
} from 'lib/cart/cart-reducer';
import type { CartLine, CartPriceLine } from 'lib/cart/cart-types';

function cartLine(overrides: Partial<CartLine> = {}): CartLine {
  return {
    lineId: 'line-1',
    listingId: 'listing-1',
    slug: 'custom-book-ornament',
    division: 'custom-ornaments',
    title: 'Custom Book Ornament',
    coverUrl: '/cover.jpg',
    optionValueIds: ['size-medium', 'bow-gold'],
    optionLabels: ['Size: Medium', 'Bow color: Antique gold'],
    personalization: null,
    quantity: 1,
    unitPriceCents: 3400,
    addedAt: '2026-11-17T12:00:00.000Z',
    ...overrides,
  };
}

function priceLine(overrides: Partial<CartPriceLine> = {}): CartPriceLine {
  return {
    lineId: 'line-1',
    status: 'ok',
    title: 'Custom Book Ornament',
    slug: 'custom-book-ornament',
    division: 'custom-ornaments',
    coverUrl: '/cover.jpg',
    optionLabels: ['Size: Medium', 'Bow color: Antique gold'],
    unitPriceCents: 3400,
    quantity: 1,
    maxQty: 10,
    ...overrides,
  };
}

describe('cartReducer', () => {
  test('add merges the same options in any order and caps the quantity', () => {
    const added = cartReducer(initialCartState, {
      type: 'add',
      line: cartLine({ quantity: 8 }),
      maxQty: 10,
    });
    const merged = cartReducer(added, {
      type: 'add',
      line: cartLine({
        lineId: 'line-2',
        quantity: 5,
        optionValueIds: ['bow-gold', 'size-medium'],
        unitPriceCents: 9999,
      }),
      maxQty: 10,
    });

    expect(merged.lines).toHaveLength(1);
    expect(merged.lines[0]).toMatchObject({
      lineId: 'line-1',
      quantity: 10,
      unitPriceCents: 3400,
    });
    expect(cartStateSubtotal(merged)).toBe(34000);

    const otherListing = cartReducer(merged, {
      type: 'add',
      line: cartLine({ lineId: 'line-3', listingId: 'listing-2', quantity: 12 }),
      maxQty: 10,
    });
    expect(otherListing.lines).toHaveLength(2);
    expect(otherListing.lines[1].quantity).toBe(10);
  });

  test('personalized lines stay separate', () => {
    const first = cartReducer(initialCartState, {
      type: 'add',
      line: cartLine({ personalization: 'The Hobbit' }),
      maxQty: 10,
    });
    const second = cartReducer(first, {
      type: 'add',
      line: cartLine({
        lineId: 'line-2',
        personalization: 'The Hobbit',
      }),
      maxQty: 10,
    });

    expect(second.lines.map((line) => line.lineId)).toEqual(['line-1', 'line-2']);
  });

  test('quantity changes stay inside 1 and the cap', () => {
    const added = cartReducer(initialCartState, {
      type: 'add',
      line: cartLine(),
      maxQty: 10,
    });
    const raised = cartReducer(added, {
      type: 'updateQuantity',
      lineId: 'line-1',
      quantity: 40,
      maxQty: 10,
    });
    const lowered = cartReducer(raised, {
      type: 'updateQuantity',
      lineId: 'line-1',
      quantity: 0,
      maxQty: 10,
    });

    expect(raised.lines[0].quantity).toBe(10);
    expect(lowered.lines[0].quantity).toBe(1);
    expect(
      cartReducer(added, {
        type: 'add',
        line: cartLine({ lineId: 'sold-out' }),
        maxQty: 0,
      }).lines,
    ).toHaveLength(1);
  });

  test('remove and clear drop lines', () => {
    const two = cartReducer(
      cartReducer(initialCartState, {
        type: 'add',
        line: cartLine(),
        maxQty: 10,
      }),
      {
        type: 'add',
        line: cartLine({ lineId: 'line-2', listingId: 'listing-2' }),
        maxQty: 10,
      },
    );
    const removed = cartReducer(two, { type: 'remove', lineId: 'line-1' });
    expect(removed.lines.map((line) => line.lineId)).toEqual(['line-2']);
    expect(cartStateSubtotal(removed)).toBe(3400);

    expect(cartReducer(removed, { type: 'clear' })).toEqual({
      lines: [],
      pricing: null,
    });
  });

  test('load replaces the cart and drops a previous price check', () => {
    const priced = cartReducer(
      cartReducer(initialCartState, {
        type: 'add',
        line: cartLine(),
        maxQty: 10,
      }),
      {
        type: 'applyPricing',
        result: { subtotalCents: 3400, lines: [priceLine()] },
      },
    );
    const loaded = cartReducer(priced, {
      type: 'load',
      lines: [cartLine({ lineId: 'stored', quantity: 3 })],
    });

    expect(loaded.pricing).toBeNull();
    expect(loaded.lines).toEqual([
      cartLine({ lineId: 'stored', quantity: 3 }),
    ]);
    expect(cartStateSubtotal(loaded)).toBe(10200);
  });

  test('applyPricing replaces snapshots and leaves blocked lines out of the subtotal', () => {
    const state = ['line-1', 'line-2', 'line-3', 'line-4', 'line-5'].reduce(
      (current, lineId) =>
        cartReducer(current, {
          type: 'add',
          line: cartLine({ lineId, listingId: lineId, quantity: 2 }),
          maxQty: 10,
        }),
      initialCartState,
    );
    const priced = cartReducer(state, {
      type: 'applyPricing',
      result: {
        subtotalCents: 0,
        lines: [
          priceLine({
            lineId: 'line-1',
            status: 'price_changed',
            title: 'Updated ornament',
            coverUrl: '/new.jpg',
            optionLabels: ['Size: Large'],
            unitPriceCents: 4000,
            quantity: 2,
          }),
          priceLine({
            lineId: 'line-2',
            status: 'qty_reduced',
            unitPriceCents: 1500,
            quantity: 1,
          }),
          priceLine({
            lineId: 'line-3',
            status: 'sold_out',
            title: 'Gone',
            unitPriceCents: 1000,
            quantity: 0,
          }),
          priceLine({ lineId: 'line-4', status: 'unavailable' }),
          priceLine({ lineId: 'line-5', status: 'options_changed' }),
        ],
      },
    });

    expect(priced.lines[0]).toMatchObject({
      title: 'Updated ornament',
      coverUrl: '/new.jpg',
      optionLabels: ['Size: Large'],
      unitPriceCents: 4000,
      quantity: 2,
    });
    expect(priced.lines[2]).toMatchObject({ title: 'Gone', quantity: 0 });
    expect(priced.lines).toHaveLength(5);
    expect(cartStateSubtotal(priced)).toBe(9500);
  });
});
