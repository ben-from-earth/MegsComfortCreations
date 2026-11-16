import { nextAvailableSlug, toListingSlug } from 'lib/helpers/listing-slug';

describe('toListingSlug', () => {
  test.each([
    ["Dragon's Hoard", 'dragons-hoard'],
    ['Dragon’s Hoard', 'dragons-hoard'],
    ['Dragonʼs Hoard', 'dragons-hoard'],
  ])('drops the apostrophe in %p', (title, slug) => {
    expect(toListingSlug(title)).toBe(slug);
  });

  test('folds accents into ASCII letters', () => {
    expect(toListingSlug('Café au lait')).toBe('cafe-au-lait');
  });

  test('collapses a run of punctuation into one dash', () => {
    expect(toListingSlug('Hello!!! World???')).toBe('hello-world');
    expect(toListingSlug('  --Hello--  ')).toBe('hello');
  });

  test('caps the slug at 80 characters and drops a trailing dash', () => {
    expect(toListingSlug('a'.repeat(90))).toBe('a'.repeat(80));
    expect(toListingSlug(`${'a'.repeat(79)} --- rest`)).toBe('a'.repeat(79));
  });
});

describe('nextAvailableSlug', () => {
  test('keeps the base when it is free', () => {
    expect(nextAvailableSlug('dragons-hoard', new Set())).toBe('dragons-hoard');
  });

  test('picks -2 and then -3', () => {
    expect(
      nextAvailableSlug('dragons-hoard', new Set(['dragons-hoard'])),
    ).toBe('dragons-hoard-2');
    expect(
      nextAvailableSlug(
        'dragons-hoard',
        new Set(['dragons-hoard', 'dragons-hoard-2']),
      ),
    ).toBe('dragons-hoard-3');
  });
});
