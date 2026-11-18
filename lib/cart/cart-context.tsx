'use client';

import {
  createContext,
  use,
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useReducer,
  useRef,
  useState,
  type ReactNode,
} from 'react';
import { z } from 'zod';
import { SHOP_DIVISION_SLUGS } from '@/shop/shop-divisions';
import { cartLineNotice } from 'lib/cart/cart-notices';
import {
  cartReducer,
  cartStateSubtotal,
  initialCartState,
  isCartLineBlocked,
} from 'lib/cart/cart-reducer';
import type {
  CartLine,
  CartPriceLine,
  CartState,
  PriceCartResult,
} from 'lib/cart/cart-types';
import { MADE_TO_ORDER_MAX_QUANTITY } from 'lib/constants/listings';
import { trpc } from 'lib/trpc/client';

const CART_STORAGE_KEY = 'mcc-cart';
const QUANTITY_PRICING_DELAY_MS = 400;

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

export type CartPricingStatus = 'idle' | 'loading' | 'error';

type CartContextValue = {
  isLoaded: boolean;
  lines: CartLine[];
  itemCount: number;
  subtotalCents: number;
  pricing: PriceCartResult | null;
  pricingStatus: CartPricingStatus;
  hasBlockedLines: boolean;
  priceLineFor: (lineId: string) => CartPriceLine | undefined;
  refreshPricing: () => void;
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
  const utils = trpc.useUtils();
  const [state, dispatch] = useReducer(cartReducer, initialCartState);
  const [isLoaded, setIsLoaded] = useState(false);
  const [drawerOpen, setDrawerOpen] = useState(false);
  const [announcement, setAnnouncement] = useState('');
  const [pricingStatus, setPricingStatus] =
    useState<CartPricingStatus>('idle');
  const linesRef = useRef(state.lines);
  const linesVersionRef = useRef(0);
  const pricingRequestRef = useRef(0);
  const quantityTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);

  // Children call refreshPricing from their own effects, which run before
  // this provider's passive effects, so the ref must be current by then.
  useLayoutEffect(() => {
    linesRef.current = state.lines;
  }, [state.lines]);

  useEffect(() => {
    let raw: string | null = null;
    try {
      raw = window.localStorage.getItem(CART_STORAGE_KEY);
    } catch {}
    dispatch({ type: 'load', lines: readStoredLines(raw) });
    setIsLoaded(true);

    function handleStorage(event: StorageEvent) {
      if (event.key !== CART_STORAGE_KEY) return;
      linesVersionRef.current += 1;
      dispatch({ type: 'load', lines: readStoredLines(event.newValue) });
    }
    window.addEventListener('storage', handleStorage);
    return () => {
      window.removeEventListener('storage', handleStorage);
      if (quantityTimerRef.current) clearTimeout(quantityTimerRef.current);
    };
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

  const announce = useCallback((message: string) => {
    setAnnouncement('');
    requestAnimationFrame(() => setAnnouncement(message));
  }, []);

  const refreshPricing = useCallback(async () => {
    const lines = linesRef.current;
    if (lines.length === 0) return;

    const linesVersion = linesVersionRef.current;
    pricingRequestRef.current += 1;
    const requestId = pricingRequestRef.current;
    setPricingStatus('loading');

    try {
      const result = await utils.client.shop.priceCart.query({ lines });
      if (requestId !== pricingRequestRef.current) return;
      setPricingStatus('idle');
      if (linesVersion !== linesVersionRef.current) return;

      dispatch({ type: 'applyPricing', result });
      const notices = result.lines.flatMap((line) => {
        const notice = cartLineNotice(line);
        return notice ? [`${line.title}: ${notice.text}.`] : [];
      });
      if (notices.length > 0) announce(notices.join(' '));
    } catch {
      if (requestId === pricingRequestRef.current) setPricingStatus('error');
    }
  }, [utils, announce]);

  useEffect(() => {
    if (drawerOpen) void refreshPricing();
  }, [drawerOpen, refreshPricing]);

  const priceLineFor = useCallback(
    (lineId: string) =>
      state.pricing?.lines.find((line) => line.lineId === lineId),
    [state.pricing],
  );

  const maxQtyFor = useCallback(
    (lineId: string) => priceLineFor(lineId)?.maxQty ?? MADE_TO_ORDER_MAX_QUANTITY,
    [priceLineFor],
  );

  const addLine = useCallback((line: NewCartLine, maxQty: number) => {
    linesVersionRef.current += 1;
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
      linesVersionRef.current += 1;
      dispatch({
        type: 'updateQuantity',
        lineId,
        quantity,
        maxQty: maxQtyFor(lineId),
      });
      if (quantityTimerRef.current) clearTimeout(quantityTimerRef.current);
      quantityTimerRef.current = setTimeout(() => {
        quantityTimerRef.current = null;
        void refreshPricing();
      }, QUANTITY_PRICING_DELAY_MS);
    },
    [maxQtyFor, refreshPricing],
  );

  const removeLine = useCallback((lineId: string) => {
    dispatch({ type: 'remove', lineId });
  }, []);

  const clear = useCallback(() => dispatch({ type: 'clear' }), []);
  const openDrawer = useCallback(() => setDrawerOpen(true), []);
  const closeDrawer = useCallback(() => setDrawerOpen(false), []);
  const requestPricing = useCallback(() => {
    void refreshPricing();
  }, [refreshPricing]);

  const value = useMemo<CartContextValue>(() => {
    const lineIds = new Set<string>();
    let itemCount = 0;
    for (const line of state.lines) {
      itemCount += line.quantity;
      lineIds.add(line.lineId);
    }
    const hasBlockedLines = (state.pricing?.lines ?? []).some(
      (line) => lineIds.has(line.lineId) && isCartLineBlocked(line.status),
    );
    return {
      isLoaded,
      lines: state.lines,
      itemCount,
      subtotalCents: cartStateSubtotal(state),
      pricing: state.pricing,
      pricingStatus,
      hasBlockedLines,
      priceLineFor,
      refreshPricing: requestPricing,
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
    pricingStatus,
    priceLineFor,
    requestPricing,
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
