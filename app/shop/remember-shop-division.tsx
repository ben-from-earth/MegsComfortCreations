'use client';

import { useEffect } from 'react';
import type { ShopDivisionSlug } from '@/shop/shop-divisions';

export const LAST_SHOP_DIVISION_KEY = 'mcc-last-shop-division';

export default function RememberShopDivision({
  division,
}: {
  division: ShopDivisionSlug;
}) {
  useEffect(() => {
    try {
      sessionStorage.setItem(LAST_SHOP_DIVISION_KEY, division);
    } catch {
      // Storage is unavailable in some private browsing modes.
    }
  }, [division]);

  return null;
}
