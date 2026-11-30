type PricedCartLine = {
  unitPriceCents: number;
  quantity: number;
};

type MergeableCartLine = {
  listingId: string;
  optionValueIds: readonly string[];
  personalization: string | null;
};

export function unitPriceCents(
  basePriceCents: number,
  selectedDeltas: readonly number[],
) {
  let extra = 0;
  for (const delta of selectedDeltas) extra += delta;
  return basePriceCents + extra;
}

export function lineTotalCents(line: PricedCartLine) {
  return line.unitPriceCents * line.quantity;
}

export function cartSubtotalCents(lines: readonly PricedCartLine[]) {
  let subtotal = 0;
  for (const line of lines) subtotal += lineTotalCents(line);
  return subtotal;
}

export function mergeKey(line: MergeableCartLine) {
  if (line.personalization !== null) return null;
  return `${line.listingId}\n${line.optionValueIds.toSorted().join('\n')}`;
}
