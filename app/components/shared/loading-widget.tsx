'use client';

import { useEffect, useState } from 'react';

const SLOW_AFTER_MS = 8000;

const SPINES = [
  { width: 14, height: 44, color: '#24493b' },
  { width: 11, height: 36, color: '#c4452a' },
  { width: 15, height: 48, color: '#ec7a85' },
  { width: 12, height: 40, color: '#d98b3a' },
  { width: 13, height: 44, color: '#3e4a6b' },
] as const;

type LoadingWidgetProps = {
  message: string;
  overlay?: boolean;
};

export default function LoadingWidget({
  message,
  overlay = false,
}: LoadingWidgetProps) {
  const [isSlow, setIsSlow] = useState(false);

  useEffect(() => {
    const timeout = setTimeout(() => setIsSlow(true), SLOW_AFTER_MS);
    return () => clearTimeout(timeout);
  }, []);

  const card = (
    <div
      role="status"
      aria-live="polite"
      className="fixed top-1/2 left-1/2 z-100 flex w-[300px] -translate-x-1/2 -translate-y-1/2 flex-col items-center gap-4 rounded-[20px] bg-[#fffdf8] px-7 pt-7 pb-6 font-(family-name:--font-nunito) text-[#1f1b18] shadow-[0_18px_44px_rgba(40,35,30,.18)]"
    >
      <div
        aria-hidden="true"
        className="flex h-[58px] items-end gap-[5px] border-b-4 border-[#a06c45] px-2.5"
      >
        {SPINES.map((spine) => (
          <span
            key={spine.color}
            className="loading-spine block rounded-[3px_3px_1px_1px]"
            style={{
              width: spine.width,
              height: spine.height,
              backgroundColor: spine.color,
            }}
          />
        ))}
      </div>
      <p className="m-0 text-center text-[17px] font-black">{message}…</p>
      {isSlow ? (
        <p className="m-0 text-center text-[13px] font-semibold text-[#5b5047]">
          Still working. Big lists can take a moment.
        </p>
      ) : null}
    </div>
  );

  if (!overlay) return card;

  return (
    <div className="fixed inset-0 z-100 bg-[rgba(43,48,40,.38)]">{card}</div>
  );
}
