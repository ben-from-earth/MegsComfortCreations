'use client';

import { useRouter } from 'next/navigation';
import { useId, useState } from 'react';
import PaneStatusMessage, {
  PANE_CARD_CLASS,
  SAVE_FAILED_MESSAGE,
  type PaneStatus,
} from '@/profile/pane-status';
import { authClient } from 'lib/auth-client';

type PreferenceRowProps = {
  label: string;
  help: string;
  isOn: boolean;
  disabled?: boolean;
  onToggle: () => void;
};

function PreferenceRow({
  label,
  help,
  isOn,
  disabled = false,
  onToggle,
}: PreferenceRowProps) {
  const switchId = useId();

  return (
    <div className="flex items-center justify-between gap-6 border-b border-[#ece3d3] py-4 last:border-b-0">
      <div className="flex min-w-0 flex-col gap-1">
        <label htmlFor={switchId} className="text-base font-extrabold">
          {label}
        </label>
        <p className="m-0 text-sm leading-[1.45] font-semibold text-[#6b645d]">
          {help}
        </p>
      </div>
      <button
        id={switchId}
        type="button"
        role="switch"
        aria-checked={isOn}
        disabled={disabled}
        onClick={onToggle}
        className={`relative h-[30px] w-[52px] flex-none cursor-pointer rounded-full border-0 p-0 transition-colors disabled:cursor-default ${isOn ? 'bg-[#24493b]' : 'bg-[#cfc3b1]'}`}
      >
        <span
          aria-hidden="true"
          className={`absolute top-[3px] left-[3px] size-6 rounded-full bg-white shadow-[0_1px_3px_rgba(31,27,24,.25)] transition-transform ${isOn ? 'translate-x-[22px]' : ''}`}
        />
      </button>
    </div>
  );
}

export default function NotificationPreferencesPane({
  orderUpdates,
}: {
  orderUpdates: boolean;
}) {
  const router = useRouter();
  const [isOrderUpdatesOn, setIsOrderUpdatesOn] = useState(orderUpdates);
  const [isSaving, setIsSaving] = useState(false);
  const [status, setStatus] = useState<PaneStatus | null>(null);
  const [isShippingOn, setIsShippingOn] = useState(false);
  const [isRestocksOn, setIsRestocksOn] = useState(false);
  const [isBlogOn, setIsBlogOn] = useState(false);

  const toggleOrderUpdates = async () => {
    const next = !isOrderUpdatesOn;
    setIsOrderUpdatesOn(next);
    setIsSaving(true);
    setStatus(null);
    const { error } = await authClient.updateUser({ orderUpdates: next });
    setIsSaving(false);
    if (error) {
      setIsOrderUpdatesOn(!next);
      setStatus({ tone: 'error', message: SAVE_FAILED_MESSAGE });
      return;
    }
    router.refresh();
  };

  return (
    <div className={PANE_CARD_CLASS}>
      <div className="flex flex-col">
        <PreferenceRow
          label="Order updates"
          help="When your order is confirmed and when Meg starts on a custom piece."
          isOn={isOrderUpdatesOn}
          disabled={isSaving}
          onToggle={toggleOrderUpdates}
        />
        <PreferenceRow
          label="Shipping updates"
          help="Tracking links and delivery notices."
          isOn={isShippingOn}
          onToggle={() => setIsShippingOn((isOn) => !isOn)}
        />
        <PreferenceRow
          label="New pieces & restocks"
          help="A heads-up when new listings go live. At most once a month."
          isOn={isRestocksOn}
          onToggle={() => setIsRestocksOn((isOn) => !isOn)}
        />
        <PreferenceRow
          label="Blog posts"
          help="New posts from Meg's blog."
          isOn={isBlogOn}
          onToggle={() => setIsBlogOn((isOn) => !isOn)}
        />
      </div>
      <PaneStatusMessage status={status} />
      <p className="m-0 text-[13px] leading-normal font-semibold text-[#6b645d]">
        Order and shipping emails about a purchase always go out, so you never
        miss a delivery.
      </p>
    </div>
  );
}
