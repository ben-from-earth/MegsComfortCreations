import OrderStatusPill, { type OrderStatus } from '@/profile/order-status-pill';
import type { ProfileOrder } from '@/profile/sample-orders';

const PROGRESS_STEPS = ['Ordered', 'Being made', 'Shipped', 'Delivered'] as const;

const PROGRESS_INDEX = {
  New: 0,
  Question: 0,
  'Being made': 1,
  'Ready to ship': 1,
  Shipped: 2,
  Delivered: 3,
} satisfies Record<OrderStatus, number>;

const LINK_BUTTON_CLASS =
  'cursor-pointer border-0 bg-transparent p-0 text-sm font-extrabold text-[#24493b] underline-offset-2 hover:underline';

function OrderProgress({ status }: { status: OrderStatus }) {
  const current = PROGRESS_INDEX[status];

  return (
    <ol aria-label="Order progress" className="m-0 flex list-none gap-2 p-0">
      {PROGRESS_STEPS.map((label, index) => (
        <li
          key={label}
          aria-current={index === current ? 'step' : undefined}
          className="flex flex-1 flex-col gap-1.5"
        >
          <span
            aria-hidden="true"
            className={`h-1.5 rounded-full ${index <= current ? 'bg-[#24493b]' : 'bg-[#e3d8c6]'}`}
          />
          <span
            className={`text-xs font-extrabold ${index <= current ? 'text-[#24493b]' : 'text-[#6b645d]'}`}
          >
            {label}
          </span>
        </li>
      ))}
    </ol>
  );
}

export default function OrderCard({ order }: { order: ProfileOrder }) {
  return (
    <article className="flex flex-col gap-4 rounded-[14px] bg-[#fffdf8] p-5 shadow-[inset_0_0_0_1px_#e6dccb]">
      <header className="flex flex-wrap items-center gap-x-3 gap-y-2">
        <h3 className="m-0 text-base font-black">Order {order.orderNumber}</h3>
        <span className="text-sm font-semibold text-[#6b645d]">
          {order.placedOn}
        </span>
        <span className="ml-auto flex items-center gap-3">
          <OrderStatusPill status={order.status} />
          <span className="font-(family-name:--font-dm-serif-display) text-xl">
            {order.total}
          </span>
        </span>
      </header>

      {order.status === 'Delivered' ? null : (
        <OrderProgress status={order.status} />
      )}

      <ul className="m-0 flex list-none flex-col gap-3 p-0">
        {order.items.map((item) => (
          <li key={item.title} className="flex items-center gap-3">
            <span
              aria-hidden="true"
              className="size-[52px] flex-none rounded-[10px]"
              style={{ backgroundColor: item.thumbnailColor }}
            />
            <span className="flex min-w-0 flex-col">
              <span className="text-[15px] font-extrabold">{item.title}</span>
              <span className="text-[13px] font-semibold text-[#6b645d]">
                {item.meta}
              </span>
            </span>
          </li>
        ))}
      </ul>

      <footer className="flex flex-wrap items-center gap-x-4 gap-y-2 border-t border-[#ece3d3] pt-3">
        <p className="m-0 flex-1 text-sm font-semibold text-[#5b5047]">
          {order.note}
        </p>
        {order.status === 'Shipped' ? (
          <button type="button" className={LINK_BUTTON_CLASS}>
            Track package
          </button>
        ) : null}
        <button type="button" className={LINK_BUTTON_CLASS}>
          Order details
        </button>
      </footer>
    </article>
  );
}
