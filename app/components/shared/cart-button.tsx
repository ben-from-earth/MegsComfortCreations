'use client';

import Link from 'next/link';
import { useCart } from 'lib/cart/cart-context';

export default function CartButton() {
  const { isLoaded, itemCount, openDrawer } = useCart();
  const count = isLoaded ? itemCount : 0;

  return (
    <Link
      href="/cart"
      aria-label={`Cart, ${count} items`}
      onClick={(event) => {
        if (event.metaKey || event.ctrlKey || event.shiftKey || event.altKey) {
          return;
        }
        event.preventDefault();
        openDrawer();
      }}
      className="relative ml-auto flex size-11 flex-none items-center justify-center rounded-full text-[#2b2826]"
    >
      <svg
        width="24"
        height="24"
        viewBox="0 0 24 24"
        fill="none"
        stroke="currentColor"
        strokeWidth="1.8"
        strokeLinecap="round"
        strokeLinejoin="round"
        aria-hidden="true"
      >
        <path d="M3 4h2l2.4 11h11.2L21 8H7" />
        <circle cx="9.5" cy="19.5" r="1.5" />
        <circle cx="17.5" cy="19.5" r="1.5" />
      </svg>
      {count > 0 ? (
        <span
          aria-hidden="true"
          className="absolute top-0.5 right-0 inline-flex h-4.5 min-w-4.5 items-center justify-center rounded-full bg-[#c4452a] px-1 font-(family-name:--font-nunito) text-[11px] font-black text-white"
        >
          {count}
        </span>
      ) : null}
    </Link>
  );
}
