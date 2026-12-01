import { PROFILE_CARD_CLASS } from '@/profile/pane-status';
import {
  ShopKpiGrid,
  wholeDollars,
  wholeNumbers,
} from '@/profile/shop-dashboard/shop-metrics';
import {
  ORDER_TIME_SLOTS,
  SAMPLE_LISTING_STATS,
  SAMPLE_ORDER_TIMES,
  SAMPLE_TRAFFIC_SOURCES,
  type DateRange,
  type OrderHeatLevel,
} from '@/profile/shop-dashboard/sample-data';

const HEAT_LEVEL_CLASS = {
  0: 'bg-[#f3ece0]',
  1: 'bg-[#d9e2d6]',
  2: 'bg-[#9fb39a]',
  3: 'bg-[#5f7f63]',
  4: 'bg-[#24493b]',
} satisfies Record<OrderHeatLevel, string>;

const CARD_TITLE_CLASS =
  'm-0 font-(family-name:--font-dm-serif-display) text-[22px] font-normal';

function TrafficSources() {
  const largestShare = Math.max(
    ...SAMPLE_TRAFFIC_SOURCES.map((source) => source.sharePct),
  );
  return (
    <section
      className={`${PROFILE_CARD_CLASS} flex min-w-0 flex-[1_1_320px] flex-col gap-4 p-6`}
    >
      <h2 className={CARD_TITLE_CLASS}>Where visitors come from</h2>
      <ul className="m-0 flex list-none flex-col gap-3 p-0">
        {SAMPLE_TRAFFIC_SOURCES.map((source) => {
          const up = source.changePct >= 0;
          return (
            <li
              key={source.name}
              className="grid grid-cols-[84px_1fr_auto_auto] items-center gap-3 text-sm font-bold"
            >
              <span>{source.name}</span>
              <span className="h-3 overflow-hidden rounded-full bg-[#efe6d6]">
                <span
                  className="block h-full rounded-full bg-[#24493b]"
                  style={{
                    width: `${(source.sharePct / largestShare) * 100}%`,
                  }}
                />
              </span>
              <span className="w-10 text-right font-extrabold">
                {source.sharePct}%
              </span>
              <span
                className={`w-12 text-right text-xs font-extrabold ${up ? 'text-[#24493b]' : 'text-[#c4452a]'}`}
              >
                {up ? '▲' : '▼'}
                {Math.abs(source.changePct)}%
              </span>
            </li>
          );
        })}
      </ul>
    </section>
  );
}

function busiestSlot() {
  let best = { dayName: '', slot: '', level: -1 };
  for (const row of SAMPLE_ORDER_TIMES) {
    row.levels.forEach((level, i) => {
      if (level > best.level) {
        best = { dayName: row.dayName, slot: ORDER_TIME_SLOTS[i], level };
      }
    });
  }
  return best;
}

const BUSIEST = busiestSlot();

function OrderTimes() {
  return (
    <section
      className={`${PROFILE_CARD_CLASS} flex min-w-0 flex-[1_1_320px] flex-col gap-4 p-6`}
    >
      <h2 className={CARD_TITLE_CLASS}>When people order</h2>
      <div
        role="img"
        aria-label={`Orders by day and time of day. Busiest: ${BUSIEST.dayName} ${BUSIEST.slot.toLowerCase()}, level ${BUSIEST.level} of 4.`}
        className="grid w-fit grid-cols-[40px_repeat(4,minmax(26px,56px))] gap-1.5 text-xs font-extrabold text-[#5b5047]"
      >
        <span />
        {ORDER_TIME_SLOTS.map((slot) => (
          <span key={slot} className="text-center">
            {slot}
          </span>
        ))}
        {SAMPLE_ORDER_TIMES.map((row) => (
          <div key={row.day} className="contents">
            <span className="flex h-[26px] items-center">{row.day}</span>
            {row.levels.map((level, i) => (
              <span
                key={ORDER_TIME_SLOTS[i]}
                className={`h-[26px] rounded-md ${HEAT_LEVEL_CLASS[level]}`}
              />
            ))}
          </div>
        ))}
      </div>
      <p className="m-0 text-sm font-semibold text-[#5b5047]">
        Busiest: {BUSIEST.dayName} {BUSIEST.slot.toLowerCase()}s. A good time to
        post new pieces.
      </p>
    </section>
  );
}

const TH_CLASS =
  'border-b border-[#e3d8c6] py-2 pr-3 text-xs font-extrabold tracking-[1px] text-[#5b5047] uppercase';
const TD_CLASS = 'border-b border-[#efe6d6] py-3 pr-3';

function ListingsTable() {
  return (
    <section className={`${PROFILE_CARD_CLASS} flex flex-col gap-4 p-6`}>
      <h2 className={CARD_TITLE_CLASS}>Listings</h2>
      <div className="overflow-x-auto">
        <table className="w-full min-w-[640px] border-collapse text-sm font-semibold text-[#3a2f28]">
          <thead>
            <tr>
              <th className={`${TH_CLASS} text-left`}>Listing</th>
              <th className={`${TH_CLASS} text-right`}>Views</th>
              <th className={`${TH_CLASS} text-right`}>Orders</th>
              <th className={`${TH_CLASS} text-right`}>Conversion</th>
              <th className={`${TH_CLASS} text-right`}>Revenue</th>
              <th className={`${TH_CLASS} text-right`}>
                Profit after materials
              </th>
            </tr>
          </thead>
          <tbody>
            {SAMPLE_LISTING_STATS.map((listing) => (
              <tr key={listing.name}>
                <td className={`${TD_CLASS} font-extrabold`}>{listing.name}</td>
                <td className={`${TD_CLASS} text-right`}>
                  {wholeNumbers.format(listing.views)}
                </td>
                <td className={`${TD_CLASS} text-right`}>
                  {wholeNumbers.format(listing.orders)}
                </td>
                <td className={`${TD_CLASS} text-right`}>
                  {listing.conversionPct}%
                </td>
                <td className={`${TD_CLASS} text-right`}>
                  {wholeDollars.format(listing.revenue)}
                </td>
                <td
                  className={`${TD_CLASS} text-right font-extrabold text-[#24493b]`}
                >
                  {wholeDollars.format(listing.profitAfterMaterials)}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </section>
  );
}

export default function StatsPane({ range }: { range: DateRange }) {
  return (
    <>
      <ShopKpiGrid range={range} />
      <div className="flex flex-wrap gap-3.5">
        <TrafficSources />
        <OrderTimes />
      </div>
      <ListingsTable />
    </>
  );
}
