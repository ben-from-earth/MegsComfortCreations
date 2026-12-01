import { TEXT_BUTTON_CLASS } from '@/components/shared/auth-fields';
import { PANE_CARD_CLASS } from '@/profile/pane-status';

export default function AddressesPane() {
  return (
    <div className="flex flex-col gap-4">
      <div className={PANE_CARD_CLASS}>
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="flex flex-col gap-1">
            <p className="m-0 text-[11px] font-black tracking-[1.6px] text-[#6b645d] uppercase">
              Default shipping
            </p>
            <p className="m-0 text-base font-extrabold">[Your name]</p>
            <p className="m-0 text-[15px] leading-normal font-semibold text-[#5b5047]">
              [Street address]
              <br />
              [City, State ZIP]
            </p>
          </div>
          <div className="flex gap-4">
            <button type="button" className={TEXT_BUTTON_CLASS}>
              Edit
            </button>
            <button type="button" className={TEXT_BUTTON_CLASS}>
              Remove
            </button>
          </div>
        </div>
      </div>
      <button
        type="button"
        className="flex h-14 cursor-pointer items-center justify-center rounded-[14px] border-2 border-dashed border-[#cfc3b1] bg-transparent text-[15px] font-black text-[#24493b] hover:bg-[#fbf6ec]"
      >
        + Add an address
      </button>
    </div>
  );
}
