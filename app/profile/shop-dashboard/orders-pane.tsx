'use client';

import Link from 'next/link';
import { useState } from 'react';
import { OUTLINED_BUTTON_CLASS } from '@/components/shared/auth-fields';
import OrderStatusPill from '@/profile/order-status-pill';
import {
  DASHBOARD_CARD_CLASS,
  centDollars,
} from '@/profile/shop-dashboard/dashboard-pane';
import {
  ORDER_QUEUES,
  SAMPLE_SHOP_ORDERS,
  type OrderQueue,
  type ShopOrder,
} from '@/profile/shop-dashboard/sample-data';

type QueueFilter = OrderQueue | 'all-open';

const URGENT_DAYS = 2;

const SORTED_ORDERS = SAMPLE_SHOP_ORDERS.toSorted(
  (a, b) =>
    (a.daysLeft ?? Number.POSITIVE_INFINITY) -
    (b.daysLeft ?? Number.POSITIVE_INFINITY),
);

const FILTERS: readonly { id: QueueFilter; label: string; count: number }[] = [
  ...ORDER_QUEUES.map((queue) => ({
    id: queue.id,
    label: queue.label,
    count: SORTED_ORDERS.filter((order) => order.queue === queue.id).length,
  })),
  { id: 'all-open', label: 'All open', count: SORTED_ORDERS.length },
];

function ShopOrderRow({ order }: { order: ShopOrder }) {
  const urgent = order.daysLeft !== null && order.daysLeft <= URGENT_DAYS;
  return (
    <li
      className={`${DASHBOARD_CARD_CLASS} flex flex-wrap items-center gap-x-5 gap-y-3 p-4`}
    >
      <span
        aria-hidden
        className="size-14 flex-none rounded-[10px]"
        style={{ backgroundColor: order.thumbnailColor }}
      />
      <div className="flex min-w-[220px] flex-1 flex-col gap-1">
        <div className="flex flex-wrap items-center gap-2 text-[13px] font-bold text-[#5b5047]">
          <span className="font-black text-[#1f1b18]">{order.number}</span>
          <span>{order.customer}</span>
          <OrderStatusPill status={order.status} />
        </div>
        <span className="text-[15px] font-black">{order.title}</span>
        <span className="text-[13px] font-semibold text-[#5b5047]">
          {order.detail}
        </span>
      </div>
      <div className="flex w-[110px] flex-col text-[13px] font-bold">
        {order.daysLeft === null ? (
          <span className="text-[#5b5047]">{order.shipBy}</span>
        ) : (
          <>
            <span className="text-xs font-extrabold tracking-[1px] text-[#5b5047] uppercase">
              Ship by
            </span>
            <span className={urgent ? 'text-[#c4452a]' : 'text-[#1f1b18]'}>
              {order.shipBy}
            </span>
          </>
        )}
      </div>
      <span className="w-[80px] text-right font-(family-name:--font-dm-serif-display) text-[22px]">
        {centDollars.format(order.total)}
      </span>
      <div className="flex flex-wrap items-center gap-3">
        {order.custom ? (
          <Link
            href="/mediacollector"
            className="text-sm font-extrabold text-[#24493b] underline-offset-2 hover:underline"
          >
            Start in Collector
          </Link>
        ) : null}
        <div className="w-fit">
          <button type="button" className={OUTLINED_BUTTON_CLASS}>
            {order.nextStep}
          </button>
        </div>
      </div>
    </li>
  );
}

export default function OrdersPane() {
  const [filter, setFilter] = useState<QueueFilter>('to-make');
  const visibleOrders =
    filter === 'all-open'
      ? SORTED_ORDERS
      : SORTED_ORDERS.filter((order) => order.queue === filter);

  return (
    <>
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap gap-2">
          {FILTERS.map((option) => {
            const active = option.id === filter;
            return (
              <button
                key={option.id}
                type="button"
                aria-pressed={active}
                onClick={() => setFilter(option.id)}
                className={`inline-flex h-9 cursor-pointer items-center rounded-full border-0 px-4 text-[13px] font-extrabold ${
                  active
                    ? 'bg-[#1f1b18] text-[#f5eee2]'
                    : 'bg-[#ebe2d3] text-[#3a2f28] hover:bg-[#e3d8c6]'
                }`}
              >
                {option.label} · {option.count}
              </button>
            );
          })}
        </div>
        <Link
          href="/orders"
          className="text-sm font-extrabold text-[#24493b] underline-offset-2 hover:underline"
        >
          Open the full Orders page →
        </Link>
      </div>
      <ul className="m-0 flex list-none flex-col gap-3 p-0">
        {visibleOrders.map((order) => (
          <ShopOrderRow key={order.number} order={order} />
        ))}
      </ul>
    </>
  );
}
