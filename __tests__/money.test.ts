import { formatPriceCents, parsePriceInput } from 'lib/helpers/money';

describe('parsePriceInput', () => {
  test.each([
    ['28', 2800],
    ['28.5', 2850],
    ['$28.50', 2850],
    ['1,200', 120000],
    ['1,200.00', 120000],
  ])('accepts %p as %p cents', (text, cents) => {
    expect(parsePriceInput(text)).toBe(cents);
  });

  test.each(['-1', 'abc', '28.555', ''])('rejects %p', (text) => {
    expect(parsePriceInput(text)).toBeNull();
  });
});

describe('formatPriceCents', () => {
  test('formats cents as US dollars', () => {
    expect(formatPriceCents(2800)).toBe('$28.00');
    expect(formatPriceCents(2850)).toBe('$28.50');
    expect(formatPriceCents(120000)).toBe('$1,200.00');
  });
});
