const APOSTROPHE = /['’ʼ]/g;
const COMBINING_MARK = /[\u0300-\u036f]/g;
const NON_SLUG_CHARACTER = /[^a-z0-9]+/g;
const EDGE_DASH = /^-+|-+$/g;

export function toListingSlug(title: string) {
  const folded = title
    .normalize('NFD')
    .replace(COMBINING_MARK, '')
    .replace(APOSTROPHE, '')
    .toLowerCase();

  return folded
    .replace(NON_SLUG_CHARACTER, '-')
    .replace(EDGE_DASH, '')
    .slice(0, 80)
    .replace(EDGE_DASH, '');
}

export function nextAvailableSlug(base: string, taken: ReadonlySet<string>) {
  if (!taken.has(base)) {
    return base;
  }

  let suffix = 2;
  let candidate = `${base}-${suffix}`;
  while (taken.has(candidate)) {
    suffix += 1;
    candidate = `${base}-${suffix}`;
  }
  return candidate;
}
