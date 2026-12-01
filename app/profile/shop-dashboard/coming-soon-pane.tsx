import { PROFILE_CARD_CLASS } from '@/profile/pane-status';

export default function ComingSoonPane({
  description,
}: {
  description: string;
}) {
  return (
    <div className={`${PROFILE_CARD_CLASS} flex flex-col gap-3 p-6`}>
      <span className="inline-flex h-6 w-fit items-center rounded-full bg-[#e3e9df] px-2.5 text-xs font-black text-[#3f5637] shadow-[inset_0_0_0_1px_#cdd8c6]">
        Admin tools · Coming soon
      </span>
      <p className="m-0 text-[15px] leading-normal font-semibold text-[#3a2f28]">
        {description}
      </p>
    </div>
  );
}
