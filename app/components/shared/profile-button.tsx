'use client';

import Link from 'next/link';
import { usePathname } from 'next/navigation';
import { accountInitials } from 'lib/auth/account-name';

export default function ProfileButton({
  userName,
}: {
  userName: string | null;
}) {
  const pathname = usePathname();

  if (userName === null) {
    return (
      <Link
        href="/login"
        aria-label="Sign in"
        className="flex size-11 flex-none items-center justify-center rounded-full bg-transparent text-[#2b2826]"
      >
        <svg
          width="26"
          height="26"
          viewBox="0 0 24 24"
          fill="none"
          stroke="currentColor"
          strokeWidth="1.8"
          strokeLinecap="round"
          strokeLinejoin="round"
          aria-hidden="true"
        >
          <circle cx="12" cy="8" r="4" />
          <path d="M4 21c1.5-4 4.5-6 8-6s6.5 2 8 6" />
        </svg>
      </Link>
    );
  }

  const isCurrent = pathname === '/profile';

  return (
    <Link
      href="/profile"
      aria-label="Your profile"
      aria-current={isCurrent ? 'page' : undefined}
      className={`flex size-11 flex-none items-center justify-center rounded-full bg-[#24493b] font-(family-name:--font-nunito) text-[15px] font-black text-[#f5eee2] no-underline ${isCurrent ? 'shadow-[0_0_0_3px_#f3f6f0,0_0_0_5px_#24493b]' : ''}`}
    >
      {accountInitials(userName)}
    </Link>
  );
}
