import type { CartPriceLine } from 'lib/cart/cart-types';
import { formatPriceCents } from 'lib/helpers/money';

type CartLineNotice = { tone: 'amber' | 'clay'; text: string };

export function cartLineNotice(line: CartPriceLine): CartLineNotice | null {
  switch (line.status) {
    case 'ok':
      return null;
    case 'price_changed':
      return {
        tone: 'amber',
        text: `Price updated to ${formatPriceCents(line.unitPriceCents)}`,
      };
    case 'qty_reduced':
      return {
        tone: 'amber',
        text: `Only ${line.maxQty} available, quantity updated`,
      };
    case 'sold_out':
      return { tone: 'clay', text: 'Sold out, remove to continue' };
    case 'unavailable':
      return { tone: 'clay', text: 'No longer available' };
    case 'options_changed':
      return {
        tone: 'clay',
        text: 'Options changed, open the listing to choose again',
      };
    default: {
      const unexpected: never = line.status;
      throw new Error(`Unexpected cart line status ${unexpected}`);
    }
  }
}
