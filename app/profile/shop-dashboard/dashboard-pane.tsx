import {
  REVENUE_CHART_MAX,
  SAMPLE_KPIS,
  SAMPLE_MONTHLY_REVENUE,
  type DateRange,
} from '@/profile/shop-dashboard/sample-data';

export const wholeDollars = new Intl.NumberFormat('en-US', {
  style: 'currency',
  currency: 'USD',
  maximumFractionDigits: 0,
});
export const centDollars = new Intl.NumberFormat('en-US', {
  style: 'currency',
  currency: 'USD',
});
export const wholeNumbers = new Intl.NumberFormat('en-US');

const MONTHS = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
] as const;

export const KPI_GRID_CLASS =
  'grid grid-cols-[repeat(auto-fit,minmax(170px,1fr))] gap-3.5';

export const DASHBOARD_CARD_CLASS =
  'rounded-[14px] bg-[#fffdf8] shadow-[inset_0_0_0_1px_#e6dccb]';

export function KpiCard({
  label,
  value,
  change,
  unit = '%',
}: {
  label: string;
  value: string;
  change: number;
  unit?: '%' | ' pts';
}) {
  const up = change >= 0;
  return (
    <div className={`${DASHBOARD_CARD_CLASS} flex flex-col gap-1.5 p-[18px]`}>
      <span className="text-xs font-extrabold tracking-[1px] text-[#5b5047] uppercase">
        {label}
      </span>
      <span className="font-(family-name:--font-dm-serif-display) text-[30px] leading-none">
        {value}
      </span>
      <span
        className={`text-[13px] font-extrabold ${up ? 'text-[#24493b]' : 'text-[#c4452a]'}`}
      >
        {up ? '▲' : '▼'} {Math.abs(change)}
        {unit} vs last year
      </span>
    </div>
  );
}

export function ShopKpiGrid({ range }: { range: DateRange }) {
  const kpis = SAMPLE_KPIS[range];
  return (
    <div className={KPI_GRID_CLASS}>
      <KpiCard
        label="Revenue"
        value={wholeDollars.format(kpis.revenue)}
        change={kpis.change.revenue}
      />
      <KpiCard
        label="Orders"
        value={wholeNumbers.format(kpis.orders)}
        change={kpis.change.orders}
      />
      <KpiCard
        label="Site visits"
        value={wholeNumbers.format(kpis.visits)}
        change={kpis.change.visits}
      />
      <KpiCard
        label="Conversion"
        value={`${kpis.conversionPct}%`}
        change={kpis.change.conversionPts}
        unit=" pts"
      />
      <KpiCard
        label="Avg. order"
        value={centDollars.format(kpis.averageOrder)}
        change={kpis.change.averageOrder}
      />
    </div>
  );
}

function seriesSummary(year: number, values: readonly number[]) {
  const months = values.flatMap((value, i) =>
    value > 0 ? [`${MONTHS[i]} ${wholeDollars.format(value)}`] : [],
  );
  return `${year}: ${months.join(', ')}`;
}

const { thisYear, lastYear } = SAMPLE_MONTHLY_REVENUE;

const CHART_LABEL = `Revenue by month. ${seriesSummary(thisYear.year, thisYear.values)}. ${seriesSummary(lastYear.year, lastYear.values)}.`;

function Bar({ value, color }: { value: number; color: string }) {
  return (
    <span
      className={`w-full max-w-[14px] rounded-t-[4px] ${color}`}
      style={{ height: `${(value / REVENUE_CHART_MAX) * 100}%` }}
    />
  );
}

function RevenueChart() {
  return (
    <section className={`${DASHBOARD_CARD_CLASS} flex flex-col gap-4 p-6`}>
      <div className="flex flex-wrap items-center justify-between gap-3">
        <h2 className="m-0 font-(family-name:--font-dm-serif-display) text-[22px] font-normal">
          Revenue by month
        </h2>
        <div className="flex gap-4 text-[13px] font-bold text-[#5b5047]">
          <span className="inline-flex items-center gap-1.5">
            <span className="size-3 rounded-[3px] bg-[#24493b]" />
            {thisYear.year}
          </span>
          <span className="inline-flex items-center gap-1.5">
            <span className="size-3 rounded-[3px] bg-[#d8ccb9]" />
            {lastYear.year}
          </span>
        </div>
      </div>
      <div role="img" aria-label={CHART_LABEL} className="flex flex-col gap-2">
        <div className="flex h-[200px] items-end gap-2 border-b border-[#e3d8c6]">
          {MONTHS.map((month, i) => (
            <div
              key={month}
              className="flex h-full flex-1 items-end justify-center gap-[3px]"
            >
              <Bar value={lastYear.values[i] ?? 0} color="bg-[#d8ccb9]" />
              <Bar value={thisYear.values[i] ?? 0} color="bg-[#24493b]" />
            </div>
          ))}
        </div>
        <div className="flex gap-2">
          {MONTHS.map((month) => (
            <span
              key={month}
              className="flex-1 text-center text-xs font-extrabold text-[#7a6d62]"
            >
              {month[0]}
            </span>
          ))}
        </div>
      </div>
    </section>
  );
}

export default function DashboardPane({ range }: { range: DateRange }) {
  return (
    <>
      <ShopKpiGrid range={range} />
      <RevenueChart />
    </>
  );
}
