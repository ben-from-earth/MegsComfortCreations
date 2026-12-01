import {
  SAMPLE_KPIS,
  type DateRange,
} from '@/profile/shop-dashboard/sample-data';
import { PROFILE_CARD_CLASS } from '@/profile/pane-status';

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

export const KPI_GRID_CLASS =
  'grid grid-cols-[repeat(auto-fit,minmax(170px,1fr))] gap-3.5';

function KpiCard({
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
    <div className={`${PROFILE_CARD_CLASS} flex flex-col gap-1.5 p-[18px]`}>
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
