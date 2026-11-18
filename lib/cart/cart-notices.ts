import type { CartPriceLine } from 'lib/cart/cart-types';
import { formatPriceCents } from 'lib/helpers/money';

export type CartLineNoticeTone = 'amber' | 'clay';

export function cartLineNotice(line: CartPriceLine) {
  switch (line.status) {
    case 'ok':
      return null;
    case 'price_changed':
      return {
        tone: 'amber',
        text: `Price updated to ${formatPriceCents(line.unitPriceCents)}`,
      } as const;
    case 'qty_reduced':
      return {
        tone: 'amber',
        text: `Only ${line.maxQty} available, quantity updated`,
      } as const;
    case 'sold_out':
      return { tone: 'clay', text: 'Sold out, remove to continue' } as const;
    case 'unavailable':
      return { tone: 'clay', text: 'No longer available' } as const;
    case 'options_changed':
      return {
        tone: 'clay',
        text: 'Options changed, open the listing to choose again',
      } as const;
    default: {
      const unexpected: never = line.status;
      throw new Error(`Unexpected cart line status ${unexpected}`);
    }
  }
}
