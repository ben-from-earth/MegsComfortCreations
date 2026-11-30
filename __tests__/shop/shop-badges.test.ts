import { shopListingBadge } from 'lib/shop/shop-queries';

const NOW = new Date('2026-11-17T12:00:00.000Z');
const DAY_MS = 24 * 60 * 60 * 1000;

function listing(overrides: Partial<Parameters<typeof shopListingBadge>[0]> = {}) {
  return {
    inventoryMode: 'made_to_order' as const,
    stockQuantity: null,
    createdAt: new Date(NOW.getTime() - 30 * DAY_MS),
    personalizationEnabled: false,
    ...overrides,
  };
}

describe('shopListingBadge', () => {
  test('sold out suppresses new and personalized', () => {
    expect(
      shopListingBadge(
        listing({
          inventoryMode: 'tracked',
          stockQuantity: 0,
          createdAt: NOW,
          personalizationEnabled: true,
        }),
        NOW,
      ),
    ).toBeNull();
  });

  test('low stock beats new and personalized', () => {
    expect(
      shopListingBadge(
        listing({
          inventoryMode: 'tracked',
          stockQuantity: 1,
          createdAt: NOW,
          personalizationEnabled: true,
        }),
        NOW,
      ),
    ).toBe('Only 1 left');

    expect(
      shopListingBadge(
        listing({
          inventoryMode: 'tracked',
          stockQuantity: 3,
          createdAt: NOW,
          personalizationEnabled: true,
        }),
        NOW,
      ),
    ).toBe('Only 3 left');

    expect(
      shopListingBadge(
        listing({
          inventoryMode: 'tracked',
          stockQuantity: 4,
          createdAt: NOW,
          personalizationEnabled: true,
        }),
        NOW,
      ),
    ).toBe('New');
  });

  test('new lasts 21 days and beats personalized', () => {
    expect(
      shopListingBadge(
        listing({
          createdAt: new Date(NOW.getTime() - 21 * DAY_MS),
          personalizationEnabled: true,
        }),
        NOW,
      ),
    ).toBe('New');

    expect(
      shopListingBadge(
        listing({
          createdAt: new Date(NOW.getTime() - 21 * DAY_MS - 1),
          personalizationEnabled: true,
        }),
        NOW,
      ),
    ).toBe('Personalized');
  });

  test('an older listing with no personalization has no badge', () => {
    expect(shopListingBadge(listing(), NOW)).toBeNull();
    expect(
      shopListingBadge(
        listing({ inventoryMode: 'tracked', stockQuantity: 4 }),
        NOW,
      ),
    ).toBeNull();
  });
});
