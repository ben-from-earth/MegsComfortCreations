// Placeholder until purchasing, messages and analytics exist.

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
