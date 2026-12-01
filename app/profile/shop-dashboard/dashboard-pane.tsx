import {
  REVENUE_CHART_MAX,
  SAMPLE_MONTHLY_REVENUE,
  type DateRange,
} from '@/profile/shop-dashboard/sample-data';
import {
  ShopKpiGrid,
  wholeDollars,
} from '@/profile/shop-dashboard/shop-metrics';
import { PROFILE_CARD_CLASS } from '@/profile/pane-status';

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
      className={`w-full max-w-3.5 rounded-t-sm ${color}`}
      style={{ height: `${(value / REVENUE_CHART_MAX) * 100}%` }}
    />
  );
}

function RevenueChart() {
  return (
    <section className={`${PROFILE_CARD_CLASS} flex flex-col gap-4 p-6`}>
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
