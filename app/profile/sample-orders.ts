// Placeholder until orders are linked to accounts.
import type { OrderStatus } from '@/profile/order-status-pill';

export type ProfileOrderItem = {
  title: string;
  meta: string;
  thumbnailColor: string;
};

export type ProfileOrder = {
  orderNumber: string;
  placedOn: string;
  status: OrderStatus;
  total: string;
  items: ProfileOrderItem[];
  note: string;
};

export const SAMPLE_ORDERS = [
  {
    orderNumber: '#CC-1042',
    placedOn: 'Nov 24, 2026',
    status: 'Being made',
    total: '$50.00',
    items: [
      {
        title: 'Custom Book Ornament',
        meta: 'Medium · Antique gold bow · 6 books',
        thumbnailColor: '#24493b',
      },
      {
        title: 'Starry Night Tassel Bookmark',
        meta: 'Gold tassel · Qty 1',
        thumbnailColor: '#3e4a6b',
      },
    ],
    note: 'Meg is binding your tiny books. Ships in about 1–2 weeks.',
  },
  {
    orderNumber: '#CC-1031',
    placedOn: 'Nov 3, 2026',
    status: 'Shipped',
    total: '$8.00',
    items: [
      {
        title: 'Dragon & Book Stack Sticker',
        meta: 'Matte · Qty 2',
        thumbnailColor: '#c4452a',
      },
    ],
    note: 'On its way. Expected Dec 2.',
  },
  {
    orderNumber: '#CC-1018',
    placedOn: 'Oct 12, 2026',
    status: 'Delivered',
    total: '$16.00',
    items: [
      {
        title: 'Tiny Book Earrings',
        meta: 'Gold hooks · Qty 1',
        thumbnailColor: '#d98b3a',
      },
    ],
    note: 'Delivered Oct 18.',
  },
] satisfies readonly ProfileOrder[];
