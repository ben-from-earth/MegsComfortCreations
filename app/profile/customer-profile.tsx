import Link from 'next/link';
import type { ReactNode } from 'react';
import AddressesPane from '@/profile/panes/addresses-pane';
import NotificationPreferencesPane from '@/profile/panes/notification-preferences-pane';
import PasswordSecurityPane from '@/profile/panes/password-security-pane';
import ProfileDetailsPane from '@/profile/panes/profile-details-pane';
import YourOrdersPane from '@/profile/panes/your-orders-pane';
import { SAMPLE_ORDERS } from '@/profile/sample-orders';
import SignOutButton from '@/profile/sign-out-button';
import { OUTLINED_BUTTON_CLASS } from '@/components/shared/auth-fields';
import { accountInitials, splitAccountName } from 'lib/auth/account-name';
import {
  profileTabHref,
  type CustomerProfileTab,
} from 'lib/auth/profile-tabs';

export type CustomerProfileUser = {
  name: string;
  email: string;
  orderUpdates: boolean;
};

const ICON_PROPS = {
  width: 20,
  height: 20,
  viewBox: '0 0 24 24',
  fill: 'none',
  stroke: 'currentColor',
  strokeWidth: 1.8,
  strokeLinecap: 'round',
  strokeLinejoin: 'round',
  'aria-hidden': true,
} as const;

const PANES = [
  {
    tab: 'orders',
    label: 'Your orders',
    intro:
      'Every order, newest first. Custom pieces show how far along they are.',
    icon: (
      <svg {...ICON_PROPS}>
        <path d="M5 7h14l-1.2 12.2a1 1 0 0 1-1 .8H7.2a1 1 0 0 1-1-.8z" />
        <path d="M9 7a3 3 0 0 1 6 0" />
      </svg>
    ),
  },
  {
    tab: 'details',
    label: 'Profile details',
    intro: 'Your name and how to reach you.',
    icon: (
      <svg {...ICON_PROPS}>
        <circle cx="12" cy="8" r="4" />
        <path d="M4 21c1.5-4 4.5-6 8-6s6.5 2 8 6" />
      </svg>
    ),
  },
  {
    tab: 'addresses',
    label: 'Addresses',
    intro: 'Saved shipping addresses for a faster checkout.',
    icon: (
      <svg {...ICON_PROPS}>
        <path d="M12 21s-7-6.2-7-11.5a7 7 0 0 1 14 0C19 14.8 12 21 12 21z" />
        <circle cx="12" cy="9.5" r="2.5" />
      </svg>
    ),
  },
  {
    tab: 'notifications',
    label: 'Notification preferences',
    intro: 'Choose which emails you get from Comfort Creations.',
    icon: (
      <svg {...ICON_PROPS}>
        <path d="M6 16V11a6 6 0 0 1 12 0v5l1.5 2h-15z" />
        <path d="M10 20a2 2 0 0 0 4 0" />
      </svg>
    ),
  },
  {
    tab: 'security',
    label: 'Password & security',
    intro: 'Change your password or sign out of other devices.',
    icon: (
      <svg {...ICON_PROPS}>
        <rect x="5" y="11" width="14" height="9" rx="2" />
        <path d="M8 11V8a4 4 0 0 1 8 0v3" />
      </svg>
    ),
  },
] satisfies readonly {
  tab: CustomerProfileTab;
  label: string;
  intro: string;
  icon: ReactNode;
}[];

function CustomerPane({
  tab,
  user,
}: {
  tab: CustomerProfileTab;
  user: CustomerProfileUser;
}) {
  switch (tab) {
    case 'details':
      return <ProfileDetailsPane name={user.name} email={user.email} />;
    case 'notifications':
      return <NotificationPreferencesPane orderUpdates={user.orderUpdates} />;
    case 'security':
      return <PasswordSecurityPane />;
    case 'orders':
      return <YourOrdersPane />;
    case 'addresses':
      return <AddressesPane />;
  }
}

export default function CustomerProfile({
  tab,
  user,
}: {
  tab: CustomerProfileTab;
  user: CustomerProfileUser;
}) {
  const activePane = PANES.find((pane) => pane.tab === tab) ?? PANES[0];
  const { firstName } = splitAccountName(user.name);

  return (
    <div className="min-h-screen bg-[#f5eee2] font-(family-name:--font-nunito) text-[#1f1b18]">
      <main className="mx-auto flex max-w-[1180px] flex-col gap-8 px-8 pt-12 pb-20">
        <div className="flex items-center gap-4">
          <span
            aria-hidden="true"
            className="flex size-14 flex-none items-center justify-center rounded-full bg-[#24493b] text-lg font-black text-[#f5eee2]"
          >
            {accountInitials(user.name)}
          </span>
          <div className="flex min-w-0 flex-col gap-0.5">
            <h1 className="m-0 font-(family-name:--font-dm-serif-display) text-[38px] leading-[1.05] font-normal">
              Hi, {firstName || 'friend'}
            </h1>
            <p className="m-0 truncate text-[15px] font-semibold text-[#6b645d]">
              {user.email}
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-start gap-8">
          <nav
            aria-label="Account settings"
            className="flex flex-[1_1_240px] flex-col gap-1.5 md:max-w-[260px]"
          >
            <p className="m-0 mb-1 px-3 text-[11px] font-black tracking-[1.6px] text-[#6b645d] uppercase">
              Your account
            </p>
            {PANES.map((pane) => {
              const isActive = pane.tab === activePane.tab;
              return (
                <Link
                  key={pane.tab}
                  href={`/profile${profileTabHref(pane.tab)}`}
                  aria-current={isActive ? 'page' : undefined}
                  className={`flex h-11 items-center gap-3 rounded-[10px] px-3 text-[15px] font-extrabold no-underline ${isActive ? 'bg-white text-[#1f1b18] shadow-[inset_3px_0_0_#c4452a,0_2px_8px_rgba(60,40,25,.08)]' : 'text-[#3a2f28] hover:bg-[#fbf6ec]'}`}
                >
                  <span
                    className={`flex flex-none ${isActive ? 'text-[#c4452a]' : 'text-[#6b645d]'}`}
                  >
                    {pane.icon}
                  </span>
                  <span className="min-w-0 flex-1">{pane.label}</span>
                  {pane.tab === 'orders' ? (
                    <span className="inline-flex h-6 min-w-6 items-center justify-center rounded-full bg-[#ebe2d3] px-2 text-xs font-black text-[#3a2f28]">
                      {SAMPLE_ORDERS.length}
                    </span>
                  ) : null}
                </Link>
              );
            })}
            <SignOutButton className={`${OUTLINED_BUTTON_CLASS} mt-4`} />
          </nav>

          <section className="flex min-w-0 flex-[999_1_560px] flex-col gap-6">
            <div className="flex flex-col gap-1">
              <h2 className="m-0 font-(family-name:--font-dm-serif-display) text-[30px] leading-[1.1] font-normal">
                {activePane.label}
              </h2>
              <p className="m-0 text-[15px] font-semibold text-[#5b5047]">
                {activePane.intro}
              </p>
            </div>
            <CustomerPane tab={activePane.tab} user={user} />
          </section>
        </div>
      </main>
    </div>
  );
}
