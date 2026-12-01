import {
  OUTLINED_BUTTON_CLASS,
  PRIMARY_BUTTON_CLASS,
} from '@/components/shared/auth-fields';
import { PROFILE_CARD_CLASS } from '@/profile/pane-status';
import {
  KPI_GRID_CLASS,
  centDollars,
  wholeDollars,
} from '@/profile/shop-dashboard/shop-metrics';
import {
  SAMPLE_EXPENSES,
  SAMPLE_FINANCES,
  TAX_SET_ASIDE_RATE,
  type DateRange,
  type ExpenseCategory,
} from '@/profile/shop-dashboard/sample-data';

const CATEGORY_PILL_CLASS = {
  Materials: 'bg-[#e3e9df] text-[#3f5637]',
  Packaging: 'bg-[#f8e3d6] text-[#8a3f22]',
  Supplies: 'bg-[#ebe2d3] text-[#5b5047]',
} satisfies Record<ExpenseCategory, string>;

function MoneyCard({
  label,
  value,
  note,
  highlight = false,
}: {
  label: string;
  value: string;
  note: string;
  highlight?: boolean;
}) {
  return (
    <div
      className={
        highlight
          ? 'flex flex-col gap-1.5 rounded-[14px] bg-[#24493b] p-[18px] text-[#f5eee2]'
          : `${PROFILE_CARD_CLASS} flex flex-col gap-1.5 p-[18px]`
      }
    >
      <span
        className={`text-xs font-extrabold tracking-[1px] uppercase ${highlight ? 'text-[#b8c4a7]' : 'text-[#5b5047]'}`}
      >
        {label}
      </span>
      <span className="font-(family-name:--font-dm-serif-display) text-[30px] leading-none">
        {value}
      </span>
      <span
        className={`text-[13px] font-bold ${highlight ? 'text-[#f5eee2]' : 'text-[#5b5047]'}`}
      >
        {note}
      </span>
    </div>
  );
}

function ExpensesCard() {
  return (
    <section
      className={`${PROFILE_CARD_CLASS} flex min-w-0 flex-[2_1_420px] flex-col gap-4 p-6`}
    >
      <div className="flex flex-wrap items-center justify-between gap-3">
        <h2 className="m-0 font-(family-name:--font-dm-serif-display) text-[22px] font-normal">
          Expenses
        </h2>
        <div className="w-fit">
          <button type="button" className={PRIMARY_BUTTON_CLASS}>
            + Add expense
          </button>
        </div>
      </div>
      <div className="overflow-x-auto">
        <table className="w-full min-w-[460px] border-collapse text-sm">
          <thead>
            <tr className="text-left text-xs tracking-[1px] text-[#5b5047] uppercase">
              <th className="border-b border-[#e3d8c6] py-2 pr-3 font-extrabold">
                Date
              </th>
              <th className="border-b border-[#e3d8c6] py-2 pr-3 font-extrabold">
                What
              </th>
              <th className="border-b border-[#e3d8c6] py-2 pr-3 font-extrabold">
                Category
              </th>
              <th className="border-b border-[#e3d8c6] py-2 text-right font-extrabold">
                Amount
              </th>
            </tr>
          </thead>
          <tbody>
            {SAMPLE_EXPENSES.map((expense) => (
              <tr key={expense.id} className="font-semibold text-[#3a2f28]">
                <td className="border-b border-[#efe6d6] py-3 pr-3 whitespace-nowrap">
                  {expense.date}
                </td>
                <td className="border-b border-[#efe6d6] py-3 pr-3">
                  {expense.description}
                </td>
                <td className="border-b border-[#efe6d6] py-3 pr-3">
                  <span
                    className={`inline-flex h-6 items-center rounded-full px-2.5 text-xs font-black ${CATEGORY_PILL_CLASS[expense.category]}`}
                  >
                    {expense.category}
                  </span>
                </td>
                <td className="border-b border-[#efe6d6] py-3 text-right font-extrabold whitespace-nowrap">
                  {centDollars.format(expense.amount)}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </section>
  );
}

function TaxCard({ setAside }: { setAside: number }) {
  return (
    <section className="flex flex-[1_1_260px] flex-col gap-3 rounded-[14px] bg-[#fbf6ec] p-6 shadow-[inset_0_0_0_1px_#e6dccb]">
      <h2 className="m-0 font-(family-name:--font-dm-serif-display) text-[22px] font-normal">
        Tax time, made easier
      </h2>
      <p className="m-0 text-[15px] leading-normal font-semibold text-[#3a2f28]">
        Set aside about <strong>{wholeDollars.format(setAside)}</strong> from
        this period, based on {TAX_SET_ASIDE_RATE * 100}% of net profit. Change
        the rate in settings.
      </p>
      <p className="m-0 text-sm leading-normal font-semibold text-[#5b5047]">
        Exports a spreadsheet of every sale, fee and expense for your
        accountant.
      </p>
      <div className="mt-auto w-fit">
        <button type="button" className={OUTLINED_BUTTON_CLASS}>
          Download year as CSV
        </button>
      </div>
    </section>
  );
}

export default function FinancesPane({ range }: { range: DateRange }) {
  const { sales, fees, shipping, materials } = SAMPLE_FINANCES[range];
  const net = sales - fees - shipping - materials;
  const netShare = sales > 0 ? Math.round((net / sales) * 100) : 0;

  return (
    <>
      <div className={KPI_GRID_CLASS}>
        <MoneyCard
          label="Sales"
          value={wholeDollars.format(sales)}
          note="Before fees"
        />
        <MoneyCard
          label="Fees"
          value={`−${wholeDollars.format(fees)}`}
          note="Card processing"
        />
        <MoneyCard
          label="Shipping"
          value={`−${wholeDollars.format(shipping)}`}
          note="Postage you paid"
        />
        <MoneyCard
          label="Materials"
          value={`−${wholeDollars.format(materials)}`}
          note="From expenses below"
        />
        <MoneyCard
          label="Net profit"
          value={wholeDollars.format(net)}
          note={`${netShare}% of sales`}
          highlight
        />
      </div>
      <div className="flex flex-wrap gap-3.5">
        <ExpensesCard />
        <TaxCard setAside={net * TAX_SET_ASIDE_RATE} />
      </div>
    </>
  );
}
