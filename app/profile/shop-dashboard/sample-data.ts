// Placeholder until purchasing, messages and analytics exist.

import type { OrderStatus } from '@/profile/order-status-pill';

export const DATE_RANGES = [
  { id: 'last-30-days', label: 'Last 30 days' },
  { id: 'last-90-days', label: 'Last 90 days' },
  { id: 'this-year', label: 'This year' },
] as const;

export type DateRange = (typeof DATE_RANGES)[number]['id'];

export const DEFAULT_DATE_RANGE: DateRange = 'last-30-days';

export type ShopKpis = {
  revenue: number;
  orders: number;
  visits: number;
  conversionPct: number;
  averageOrder: number;
  /** Percent change vs last year, except conversion which is in points. */
  change: {
    revenue: number;
    orders: number;
    visits: number;
    conversionPts: number;
    averageOrder: number;
  };
};

export const SAMPLE_KPIS = {
  'last-30-days': {
    revenue: 2480,
    orders: 64,
    visits: 3910,
    conversionPct: 1.6,
    averageOrder: 38.75,
    change: {
      revenue: 18,
      orders: 12,
      visits: 31,
      conversionPts: -0.2,
      averageOrder: 5,
    },
  },
  'last-90-days': {
    revenue: 6920,
    orders: 181,
    visits: 10240,
    conversionPct: 1.8,
    averageOrder: 38.2,
    change: {
      revenue: 22,
      orders: 15,
      visits: 27,
      conversionPts: 0.1,
      averageOrder: 6,
    },
  },
  'this-year': {
    revenue: 21350,
    orders: 566,
    visits: 38700,
    conversionPct: 1.5,
    averageOrder: 37.7,
    change: {
      revenue: 34,
      orders: 29,
      visits: 41,
      conversionPts: -0.1,
      averageOrder: 4,
    },
  },
} satisfies Record<DateRange, ShopKpis>;

export type ShopFinances = {
  sales: number;
  fees: number;
  shipping: number;
  materials: number;
};

export const SAMPLE_FINANCES = {
  'last-30-days': { sales: 2480, fees: 98, shipping: 214, materials: 386 },
  'last-90-days': { sales: 6920, fees: 271, shipping: 590, materials: 1040 },
  'this-year': { sales: 21350, fees: 835, shipping: 1820, materials: 3210 },
} satisfies Record<DateRange, ShopFinances>;

export const TAX_SET_ASIDE_RATE = 0.25;

export type ExpenseCategory = 'Materials' | 'Packaging' | 'Supplies';

export type ShopExpense = {
  id: string;
  date: string;
  description: string;
  category: ExpenseCategory;
  amount: number;
};

export const SAMPLE_EXPENSES = [
  {
    id: 'exp-1',
    date: 'Nov 27',
    description: 'Glass ornament balls (48)',
    category: 'Materials',
    amount: 62.4,
  },
  {
    id: 'exp-2',
    date: 'Nov 22',
    description: 'Velvet ribbon, 3 colors',
    category: 'Materials',
    amount: 28.15,
  },
  {
    id: 'exp-3',
    date: 'Nov 19',
    description: 'Sticker paper & laminate',
    category: 'Materials',
    amount: 41,
  },
  {
    id: 'exp-4',
    date: 'Nov 12',
    description: 'Padded gift boxes (50)',
    category: 'Packaging',
    amount: 54.99,
  },
  {
    id: 'exp-5',
    date: 'Nov 3',
    description: 'Printer ink',
    category: 'Supplies',
    amount: 38.5,
  },
] satisfies readonly ShopExpense[];

export type TrafficSource = {
  name: string;
  sharePct: number;
  changePct: number;
};

export const SAMPLE_TRAFFIC_SOURCES = [
  { name: 'Instagram', sharePct: 34, changePct: 12 },
  { name: 'TikTok', sharePct: 26, changePct: 64 },
  { name: 'Direct', sharePct: 18, changePct: 5 },
  { name: 'Google', sharePct: 13, changePct: 9 },
  { name: 'Pinterest', sharePct: 9, changePct: -8 },
] satisfies readonly TrafficSource[];

export const ORDER_TIME_SLOTS = [
  'Morning',
  'Midday',
  'Evening',
  'Night',
] as const;

export type OrderHeatLevel = 0 | 1 | 2 | 3 | 4;

export type OrderTimesRow = {
  day: string;
  dayName: string;
  levels: readonly [
    OrderHeatLevel,
    OrderHeatLevel,
    OrderHeatLevel,
    OrderHeatLevel,
  ];
};

export const SAMPLE_ORDER_TIMES = [
  { day: 'Mon', dayName: 'Monday', levels: [1, 2, 2, 1] },
  { day: 'Tue', dayName: 'Tuesday', levels: [1, 1, 2, 1] },
  { day: 'Wed', dayName: 'Wednesday', levels: [1, 2, 3, 1] },
  { day: 'Thu', dayName: 'Thursday', levels: [1, 2, 2, 1] },
  { day: 'Fri', dayName: 'Friday', levels: [1, 1, 2, 2] },
  { day: 'Sat', dayName: 'Saturday', levels: [2, 3, 3, 2] },
  { day: 'Sun', dayName: 'Sunday', levels: [2, 3, 4, 2] },
] satisfies readonly OrderTimesRow[];

export type ListingStats = {
  name: string;
  views: number;
  orders: number;
  conversionPct: number;
  revenue: number;
  profitAfterMaterials: number;
};

export const SAMPLE_LISTING_STATS = [
  {
    name: 'Custom Book Ornament',
    views: 4210,
    orders: 96,
    conversionPct: 2.3,
    revenue: 4416,
    profitAfterMaterials: 3310,
  },
  {
    name: 'Dragon & Book Stack Sticker',
    views: 6880,
    orders: 212,
    conversionPct: 3.1,
    revenue: 1018,
    profitAfterMaterials: 874,
  },
  {
    name: 'Floral Cathedral Bookmark',
    views: 2940,
    orders: 74,
    conversionPct: 2.5,
    revenue: 888,
    profitAfterMaterials: 702,
  },
  {
    name: 'Tiny Library Shelf Ornament',
    views: 1720,
    orders: 31,
    conversionPct: 1.8,
    revenue: 1054,
    profitAfterMaterials: 790,
  },
  {
    name: 'Tiny Book Earrings',
    views: 1390,
    orders: 22,
    conversionPct: 1.6,
    revenue: 352,
    profitAfterMaterials: 268,
  },
] satisfies readonly ListingStats[];

export type ThreadMessage = {
  from: 'customer' | 'shop';
  text: string;
  meta: string;
};

export type ThreadOrder = {
  number: string;
  status: OrderStatus;
  title: string;
  details: readonly string[];
  shipBy: string;
  bookList?: { books: readonly string[]; more: number };
  customerLine: string;
};

export type MessageThread = {
  id: string;
  name: string;
  avatarColor: string;
  orderLine: string;
  when: string;
  needsReply: boolean;
  messages: readonly ThreadMessage[];
  order: ThreadOrder;
  draft: string;
};

export const SAVED_REPLIES = [
  {
    label: 'Holiday shipping',
    text: "Hi! Orders placed by Dec 10 ship in time for Christmas. Yours is in the queue and I'll keep you posted.",
  },
  {
    label: 'Change request',
    text: "No problem at all! I've updated your order. Thanks for letting me know before I started.",
  },
  {
    label: 'Thank you',
    text: 'Thank you so much for your order! I hope it brings you lots of joy.',
  },
] as const;

export const SAMPLE_THREADS: readonly MessageThread[] = [
  {
    id: 'sam',
    name: 'Sam Ortiz',
    avatarColor: '#c4452a',
    orderLine: 'Order #CC-1047 · Tiny Library Shelf Ornament',
    when: '2h',
    needsReply: true,
    messages: [
      {
        from: 'customer',
        text: "Hi! Is there any way to get this before Christmas? It's a gift for my sister.",
        meta: 'Sam · 2h ago',
      },
    ],
    order: {
      number: '#CC-1047',
      status: 'New',
      title: 'Tiny Library Shelf Ornament',
      details: ['Personalized', '8 books'],
      shipBy: 'Dec 13',
      bookList: {
        books: [
          'Circe / Madeline Miller',
          'The Night Circus / Erin Morgenstern',
        ],
        more: 6,
      },
      customerLine: 'Customer since Nov 2026 · 1 order',
    },
    draft:
      "Hi Sam! Yes, if you're happy with it, I can bump your ornament up so it ships by Dec 13 and arrives before Christmas. I'll message you as soon as it's on its way!",
  },
  {
    id: 'hannah',
    name: 'Hannah Lee',
    avatarColor: '#3e4a6b',
    orderLine: 'Order #CC-1036 · Floral Cathedral Bookmark',
    when: '5h',
    needsReply: true,
    messages: [
      {
        from: 'customer',
        text: 'Could I change one tassel to gold? Sorry for the late change!',
        meta: 'Hannah · 5h ago',
      },
    ],
    order: {
      number: '#CC-1036',
      status: 'Ready to ship',
      title: 'Floral Cathedral Bookmark',
      details: ['Green tassel', 'Qty 2'],
      shipBy: 'Dec 2',
      customerLine: 'Customer since Aug 2026 · 3 orders',
    },
    draft:
      "Hi Hannah! Of course, I've switched one tassel to gold. Your bookmarks are packed and ship tomorrow.",
  },
  {
    id: 'priya',
    name: 'Priya N.',
    avatarColor: '#d98b3a',
    orderLine: 'Question · Custom ornament',
    when: 'Yesterday',
    needsReply: true,
    messages: [
      {
        from: 'customer',
        text: 'Do you do ornaments with more than 10 books? I read a lot this year 😅',
        meta: 'Priya · yesterday',
      },
    ],
    order: {
      number: 'No order yet',
      status: 'Question',
      title: 'Asking about a 12-book ornament',
      details: [],
      shipBy: '—',
      customerLine: 'Customer since new · no orders yet',
    },
    draft:
      'Hi Priya! I love that you read so much! I can make a larger ornament for up to 14 books. Want me to set up a custom listing for you?',
  },
  {
    id: 'emma',
    name: 'Emma Reyes',
    avatarColor: '#24493b',
    orderLine: 'Order #CC-1042 · Custom Book Ornament',
    when: 'Nov 26',
    needsReply: false,
    messages: [
      {
        from: 'customer',
        text: 'Just sent my list! So excited.',
        meta: 'Emma · Nov 24',
      },
      {
        from: 'shop',
        text: "Got it, thank you! I'll send a photo once it's done.",
        meta: 'You · Nov 26',
      },
    ],
    order: {
      number: '#CC-1042',
      status: 'Being made',
      title: 'Custom Book Ornament',
      details: ['Medium', 'Antique gold bow'],
      shipBy: 'Dec 8',
      bookList: {
        books: ['The Hobbit / J. R. R. Tolkien', 'Circe / Madeline Miller'],
        more: 4,
      },
      customerLine: 'Customer since Oct 2026 · 3 orders',
    },
    draft:
      "Hi Emma! Your ornament is coming along nicely. I'll send a photo before it ships on Dec 8.",
  },
];

export const THREADS_NEEDING_REPLY = SAMPLE_THREADS.filter(
  (thread) => thread.needsReply,
).length;

export const ORDER_QUEUES = [
  { id: 'to-make', label: 'To make' },
  { id: 'ready-to-ship', label: 'Ready to ship' },
  { id: 'shipped', label: 'Shipped' },
] as const;

export type OrderQueue = (typeof ORDER_QUEUES)[number]['id'];

export type ShopOrder = {
  number: string;
  customer: string;
  status: OrderStatus;
  queue: OrderQueue;
  title: string;
  detail: string;
  shipBy: string;
  /** Null once the order has shipped. */
  daysLeft: number | null;
  total: number;
  custom: boolean;
  nextStep: string;
  thumbnailColor: string;
};

export const SAMPLE_SHOP_ORDERS: readonly ShopOrder[] = [
  {
    number: '#CC-1047',
    customer: 'Sam Ortiz',
    status: 'New',
    queue: 'to-make',
    title: 'Tiny Library Shelf Ornament',
    detail: 'Personalized · 8 books · 5 of 8 covers already in your Library',
    shipBy: 'Dec 13',
    daysLeft: 13,
    total: 34,
    custom: true,
    nextStep: 'Mark as started',
    thumbnailColor: '#6b4a2a',
  },
  {
    number: '#CC-1042',
    customer: 'Emma Reyes',
    status: 'Being made',
    queue: 'to-make',
    title: 'Custom Book Ornament',
    detail: 'Medium · Antique gold bow · 6 books · all covers ready',
    shipBy: 'Dec 8',
    daysLeft: 8,
    total: 50,
    custom: true,
    nextStep: 'Mark as made',
    thumbnailColor: '#24493b',
  },
  {
    number: '#CC-1036',
    customer: 'Hannah Lee',
    status: 'Ready to ship',
    queue: 'ready-to-ship',
    title: 'Floral Cathedral Bookmark ×2',
    detail: 'Green tassel · customer asked to change one to gold',
    shipBy: 'Tomorrow',
    daysLeft: 1,
    total: 24,
    custom: false,
    nextStep: 'Buy shipping label',
    thumbnailColor: '#b5838d',
  },
  {
    number: '#CC-1044',
    customer: 'Jo Kim',
    status: 'New',
    queue: 'to-make',
    title: 'Dragon & Book Stack Sticker ×3',
    detail: 'Matte',
    shipBy: 'Dec 4',
    daysLeft: 4,
    total: 12,
    custom: false,
    nextStep: 'Mark as packed',
    thumbnailColor: '#3e4a6b',
  },
  {
    number: '#CC-1029',
    customer: 'Olivia Park',
    status: 'Shipped',
    queue: 'shipped',
    title: 'Dragon & Book Stack Sticker ×6',
    detail: 'Tracking: in transit',
    shipBy: 'Shipped Nov 6',
    daysLeft: null,
    total: 24,
    custom: false,
    nextStep: 'Track package',
    thumbnailColor: '#3e4a6b',
  },
];

export const REVENUE_CHART_MAX = 3500;

export const SAMPLE_MONTHLY_REVENUE = {
  thisYear: {
    year: 2026,
    values: [
      980, 1040, 1210, 1180, 1390, 1450, 1520, 1610, 1880, 2650, 3100, 0,
    ],
  },
  lastYear: {
    year: 2025,
    values: [
      720, 760, 900, 880, 1010, 1100, 1150, 1240, 1400, 2010, 2390, 3420,
    ],
  },
} satisfies Record<string, { year: number; values: readonly number[] }>;
