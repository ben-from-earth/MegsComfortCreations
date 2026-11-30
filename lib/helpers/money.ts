const USD_FORMAT = new Intl.NumberFormat('en-US', {
  style: 'currency',
  currency: 'USD',
});

const PRICE_INPUT = /^(\d{1,3}(?:,\d{3})*|\d+)(?:\.(\d{1,2}))?$/;

export function formatPriceCents(cents: number) {
  return USD_FORMAT.format(cents / 100);
}

export function parsePriceInput(text: string) {
  const trimmed = text.trim().replace(/^\$/, '').trim();
  const match = PRICE_INPUT.exec(trimmed);
  if (!match) {
    return null;
  }

  const dollars = Number(match[1].replace(/,/g, ''));
  const cents = Number((match[2] ?? '').padEnd(2, '0'));
  if (!Number.isSafeInteger(dollars) || !Number.isSafeInteger(cents)) {
    return null;
  }

  const totalCents = dollars * 100 + cents;
  if (!Number.isSafeInteger(totalCents)) {
    return null;
  }
  return totalCents;
}
