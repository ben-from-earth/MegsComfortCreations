export type PaneStatus = { tone: 'success' | 'error'; message: string };

export const SAVE_FAILED_MESSAGE = "Couldn't save that. Try again.";

export const PROFILE_CARD_CLASS =
  'rounded-[14px] bg-[#fffdf8] shadow-[inset_0_0_0_1px_#e6dccb]';

export const PANE_CARD_CLASS = `flex flex-col gap-5 p-6 ${PROFILE_CARD_CLASS}`;

export default function PaneStatusMessage({
  status,
}: {
  status: PaneStatus | null;
}) {
  return (
    <p
      role="status"
      className={`m-0 min-h-5 text-sm font-bold ${status?.tone === 'error' ? 'text-[#9a3b26]' : 'text-[#24493b]'}`}
    >
      {status?.message}
    </p>
  );
}
