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
