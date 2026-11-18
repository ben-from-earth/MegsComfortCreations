import type { Metadata } from 'next';
import CartView from '@/cart/cart-view';

export const metadata: Metadata = {
  title: 'Your cart · Comfort Creations by Meg',
};

export default function CartPage() {
  return (
    <div className="min-h-screen bg-[#f5eee2] font-(family-name:--font-nunito) text-[#1f1b18]">
      <CartView />
    </div>
  );
}
