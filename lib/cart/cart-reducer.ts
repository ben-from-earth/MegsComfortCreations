import { cartSubtotalCents, mergeKey } from 'lib/cart/cart-pricing';
import type {
  CartLine,
  CartLineStatus,
  PriceCartResult,
} from 'lib/cart/cart-types';

export type CartReducerState = {
  lines: CartLine[];
  pricing: PriceCartResult | null;
};

export const initialCartState: CartReducerState = {
  lines: [],
  pricing: null,
};

export type CartAction =
  | { type: 'add'; line: CartLine; maxQty: number }
  | { type: 'updateQuantity'; lineId: string; quantity: number; maxQty: number }
  | { type: 'remove'; lineId: string }
  | { type: 'clear' }
  | { type: 'load'; lines: CartLine[] }
  | { type: 'applyPricing'; result: PriceCartResult };

const BLOCKED_CART_LINE_STATUSES = new Set<CartLineStatus>([
  'unavailable',
  'sold_out',
  'options_changed',
]);

export function isCartLineBlocked(status: CartLineStatus) {
  return BLOCKED_CART_LINE_STATUSES.has(status);
}

function copyLine(line: CartLine, quantity = line.quantity): CartLine {
  return {
    ...line,
    optionValueIds: [...line.optionValueIds],
    optionLabels: [...line.optionLabels],
    quantity,
  };
}

function clampedQuantity(quantity: number, maxQty: number) {
  if (maxQty < 1) return null;
  const whole = Math.trunc(quantity);
  if (whole < 1) return 1;
  if (whole > maxQty) return maxQty;
  return whole;
}

function addLine(
  state: CartReducerState,
  line: CartLine,
  maxQty: number,
): CartReducerState {
  const quantity = clampedQuantity(line.quantity, maxQty);
  if (quantity === null) return state;

  const incoming = copyLine(line, quantity);
  const key = mergeKey(incoming);
  if (key !== null) {
    const existing = state.lines.find((current) => mergeKey(current) === key);
    if (existing) {
      const merged = clampedQuantity(
        existing.quantity + incoming.quantity,
        maxQty,
      );
      if (merged === null) return state;
      return {
        ...state,
        lines: state.lines.map((current) =>
          current.lineId === existing.lineId
            ? { ...current, quantity: merged }
            : current,
        ),
      };
    }
  }

  return { ...state, lines: [...state.lines, incoming] };
}

function updateQuantity(
  state: CartReducerState,
  lineId: string,
  quantity: number,
  maxQty: number,
): CartReducerState {
  const nextQuantity = clampedQuantity(quantity, maxQty);
  if (nextQuantity === null) return state;

  let found = false;
  const lines = state.lines.map((line) => {
    if (line.lineId !== lineId) return line;
    found = true;
    if (line.quantity === nextQuantity) return line;
    return { ...line, quantity: nextQuantity };
  });
  if (!found) return state;
  return { ...state, lines };
}

export function cartReducer(
  state: CartReducerState,
  action: CartAction,
): CartReducerState {
  switch (action.type) {
    case 'add':
      return addLine(state, action.line, action.maxQty);
    case 'updateQuantity':
      return updateQuantity(
        state,
        action.lineId,
        action.quantity,
        action.maxQty,
      );
    case 'remove':
      return {
        ...state,
        lines: state.lines.filter((line) => line.lineId !== action.lineId),
      };
    case 'clear':
      return { lines: [], pricing: null };
    case 'load':
      return {
        lines: action.lines.map((line) => copyLine(line)),
        pricing: null,
      };
    case 'applyPricing':
      return applyPricing(state, action.result);
    default: {
      const unexpected: never = action;
      throw new Error(`Unexpected cart action ${unexpected}`);
    }
  }
}

function applyPricing(
  state: CartReducerState,
  result: PriceCartResult,
): CartReducerState {
  const pricedById = new Map(result.lines.map((line) => [line.lineId, line]));
  return {
    lines: state.lines.map((line) => {
      const priced = pricedById.get(line.lineId);
      if (!priced) return line;
      return {
        ...line,
        title: priced.title,
        slug: priced.slug,
        division: priced.division,
        coverUrl: priced.coverUrl,
        optionLabels: [...priced.optionLabels],
        unitPriceCents: priced.unitPriceCents,
        quantity: priced.quantity,
      };
    }),
    pricing: {
      subtotalCents: result.subtotalCents,
      lines: result.lines.map((line) => ({
        ...line,
        optionLabels: [...line.optionLabels],
      })),
    },
  };
}

export function cartStateSubtotal(state: CartReducerState) {
  const blocked = new Set(
    (state.pricing?.lines ?? [])
      .filter((line) => isCartLineBlocked(line.status))
      .map((line) => line.lineId),
  );
  return cartSubtotalCents(
    state.lines.filter((line) => !blocked.has(line.lineId)),
  );
}
