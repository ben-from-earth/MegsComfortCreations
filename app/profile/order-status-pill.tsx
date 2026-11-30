export const ORDER_STATUS_STYLES = {
  New: 'bg-[#fbefea] text-[#9a3b26]',
  'Being made': 'bg-[#f6ead6] text-[#6b4a14]',
  'Ready to ship': 'bg-[#e9e6f2] text-[#4b3f8a]',
  Shipped: 'bg-[#e4ebea] text-[#2f5452]',
  Delivered: 'bg-[#e3e9df] text-[#3f5637]',
  Question: 'bg-[#efebe5] text-[#4a443f]',
} as const;

export type OrderStatus = keyof typeof ORDER_STATUS_STYLES;

export default function OrderStatusPill({ status }: { status: OrderStatus }) {
  return (
    <span
      className={`inline-flex h-6 flex-none items-center rounded-full px-2.5 text-xs font-black whitespace-nowrap ${ORDER_STATUS_STYLES[status]}`}
    >
      {status}
    </span>
  );
}
