'use client';

import {
  createContext,
  use,
  useCallback,
  useEffect,
  useMemo,
  useReducer,
  useState,
  type ReactNode,
} from 'react';
import { z } from 'zod';
import { SHOP_DIVISION_SLUGS } from '@/shop/shop-divisions';
import {
  cartReducer,
  cartStateSubtotal,
  initialCartState,
} from 'lib/cart/cart-reducer';
import type {
  CartLine,
  CartState,
  PriceCartResult,
} from 'lib/cart/cart-types';
import { MADE_TO_ORDER_MAX_QUANTITY } from 'lib/constants/listings';

const CART_STORAGE_KEY = 'mcc-cart';

const cartStateSchema = z.object({
  version: z.literal(1),
  lines: z.array(
    z.object({
      lineId: z.string().min(1),
      listingId: z.string().min(1),
      slug: z.string(),
      division: z.enum(SHOP_DIVISION_SLUGS),
      title: z.string(),
      coverUrl: z.string().nullable(),
      optionValueIds: z.array(z.string()),
      optionLabels: z.array(z.string()),
      personalization: z.string().nullable(),
      quantity: z.number().int().min(1),
      unitPriceCents: z.number().int().min(0),
      addedAt: z.string(),
    }),
  ),
});

export type NewCartLine = Omit<CartLine, 'lineId' | 'addedAt'>;

type CartContextValue = {
  isLoaded: boolean;
  lines: CartLine[];
  itemCount: number;
  subtotalCents: number;
  pricing: PriceCartResult | null;
  addLine: (line: NewCartLine, maxQty: number) => void;
  updateQuantity: (lineId: string, quantity: number) => void;
  removeLine: (lineId: string) => void;
  clear: () => void;
  maxQtyFor: (lineId: string) => number;
  drawerOpen: boolean;
  openDrawer: () => void;
  closeDrawer: () => void;
  announce: (message: string) => void;
};

const CartContext = createContext<CartContextValue | null>(null);

function readStoredLines(raw: string | null) {
  if (!raw) return [];
  try {
    const parsed = cartStateSchema.safeParse(JSON.parse(raw));
    return parsed.success ? parsed.data.lines : [];
  } catch {
    return [];
  }
}

export function CartProvider({ children }: { children: ReactNode }) {
  const [state, dispatch] = useReducer(cartReducer, initialCartState);
  const [isLoaded, setIsLoaded] = useState(false);
  const [drawerOpen, setDrawerOpen] = useState(false);
  const [announcement, setAnnouncement] = useState('');

  useEffect(() => {
    let raw: string | null = null;
    try {
      raw = window.localStorage.getItem(CART_STORAGE_KEY);
    } catch {}
    dispatch({ type: 'load', lines: readStoredLines(raw) });
    setIsLoaded(true);

    function handleStorage(event: StorageEvent) {
      if (event.key !== CART_STORAGE_KEY) return;
      dispatch({ type: 'load', lines: readStoredLines(event.newValue) });
    }
    window.addEventListener('storage', handleStorage);
    return () => window.removeEventListener('storage', handleStorage);
  }, []);

  useEffect(() => {
    if (!isLoaded) return;
    try {
      window.localStorage.setItem(
        CART_STORAGE_KEY,
        JSON.stringify({
          version: 1,
          lines: state.lines,
        } satisfies CartState),
      );
    } catch {}
  }, [isLoaded, state.lines]);

  const maxQtyFor = useCallback(
    (lineId: string) =>
      state.pricing?.lines.find((line) => line.lineId === lineId)?.maxQty ??
      MADE_TO_ORDER_MAX_QUANTITY,
    [state.pricing],
  );

  const addLine = useCallback((line: NewCartLine, maxQty: number) => {
    dispatch({
      type: 'add',
      line: {
        ...line,
        lineId: crypto.randomUUID(),
        addedAt: new Date().toISOString(),
      },
      maxQty,
    });
  }, []);

  const updateQuantity = useCallback(
    (lineId: string, quantity: number) => {
      dispatch({
        type: 'updateQuantity',
        lineId,
        quantity,
        maxQty: maxQtyFor(lineId),
      });
    },
    [maxQtyFor],
  );

  const removeLine = useCallback((lineId: string) => {
    dispatch({ type: 'remove', lineId });
  }, []);

  const clear = useCallback(() => dispatch({ type: 'clear' }), []);
  const openDrawer = useCallback(() => setDrawerOpen(true), []);
  const closeDrawer = useCallback(() => setDrawerOpen(false), []);

  const announce = useCallback((message: string) => {
    setAnnouncement('');
    requestAnimationFrame(() => setAnnouncement(message));
  }, []);

  const value = useMemo<CartContextValue>(() => {
    let itemCount = 0;
    for (const line of state.lines) itemCount += line.quantity;
    return {
      isLoaded,
      lines: state.lines,
      itemCount,
      subtotalCents: cartStateSubtotal(state),
      pricing: state.pricing,
      addLine,
      updateQuantity,
      removeLine,
      clear,
      maxQtyFor,
      drawerOpen,
      openDrawer,
      closeDrawer,
      announce,
    };
  }, [
    state,
    isLoaded,
    addLine,
    updateQuantity,
    removeLine,
    clear,
    maxQtyFor,
    drawerOpen,
    openDrawer,
    closeDrawer,
    announce,
  ]);

  return (
    <CartContext value={value}>
      {children}
      <div aria-live="polite" className="sr-only">
        {announcement}
      </div>
    </CartContext>
  );
}

export function useCart() {
  const cart = use(CartContext);
  if (!cart) throw new Error('useCart must be used inside CartProvider');
  return cart;
}
