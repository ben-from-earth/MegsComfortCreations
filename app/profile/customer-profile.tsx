import Link from 'next/link';
import type { ReactNode } from 'react';
import AddressesPane from '@/profile/panes/addresses-pane';
import NotificationPreferencesPane from '@/profile/panes/notification-preferences-pane';
import PasswordSecurityPane from '@/profile/panes/password-security-pane';
import ProfileDetailsPane from '@/profile/panes/profile-details-pane';
import YourOrdersPane from '@/profile/panes/your-orders-pane';
import { SAMPLE_ORDERS } from '@/profile/sample-orders';
import SignOutButton from '@/profile/sign-out-button';
import { accountInitials, splitAccountName } from 'lib/auth/account-name';
import { profileTabHref, type CustomerProfileTab } from 'lib/auth/profile-tabs';

type CustomerProfileUser = {
  name: string;
  email: string;
  orderUpdates: boolean;
};

const ICON_PROPS = {
  width: 18,
  height: 18,
  viewBox: '0 0 24 24',
  fill: 'none',
  stroke: 'currentColor',
  strokeWidth: 1.9,
  strokeLinecap: 'round',
  strokeLinejoin: 'round',
  'aria-hidden': true,
} as const;

const ITEM_CLASS =
  'flex h-[42px] items-center gap-3 rounded-[10px] px-3 text-sm font-extrabold no-underline';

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
    intro: 'Your name and email.',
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
    intro: 'A receipt goes out with every order. Choose any extra emails.',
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
    intro: 'Change your password.',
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
  const firstName = splitAccountName(user.name).firstName || 'friend';
  const title =
    activePane.tab === 'orders' ? `Hi, ${firstName}` : activePane.label;

  return (
    <div className="flex min-h-screen flex-wrap bg-[#f5eee2] font-(family-name:--font-nunito) text-[#1f1b18]">
      <nav
        aria-label="Account settings"
        className="flex w-full flex-col bg-[#24493b] px-3.5 pt-6 pb-4 text-[#f5eee2] md:sticky md:top-0 md:h-dvh md:w-[260px] md:max-w-[260px] md:shrink-0 md:self-start"
      >
        <div className="flex min-h-0 flex-1 flex-col gap-[18px] md:overflow-y-auto">
          <div className="flex items-center gap-3 px-2">
            <span
              aria-hidden="true"
              className="flex size-10 flex-none items-center justify-center rounded-full bg-[#f5eee2] text-[15px] font-black text-[#24493b]"
            >
              {accountInitials(user.name)}
            </span>
            <span className="flex min-w-0 flex-col">
              <span className="truncate text-[15px] font-black">
                {firstName}
              </span>
              <span className="truncate text-xs font-bold text-[#b8c4a7]">
                {user.email}
              </span>
            </span>
          </div>

          <div className="flex flex-col gap-1">
            <p className="m-0 mb-1 px-3 text-[11px] font-black tracking-[1.6px] text-[#9fb39a] uppercase">
              Your account
            </p>
            {PANES.map((pane) => {
              const isActive = pane.tab === activePane.tab;
              return (
                <Link
                  key={pane.tab}
                  href={profileTabHref(pane.tab)}
                  aria-current={isActive ? 'page' : undefined}
                  className={`${ITEM_CLASS} ${isActive ? 'bg-[#f5eee2] text-[#24493b]' : 'text-[#f5eee2] hover:bg-[rgba(245,238,226,.08)]'}`}
                >
                  {pane.icon}
                  <span className="min-w-0 flex-1">{pane.label}</span>
                  {pane.tab === 'orders' ? (
                    <span
                      className={`inline-flex h-5 min-w-5 items-center justify-center rounded-full px-1.5 text-[11px] font-black ${isActive ? 'bg-[#24493b] text-[#f5eee2]' : 'bg-[rgba(245,238,226,.18)] text-[#f5eee2]'}`}
                    >
                      {SAMPLE_ORDERS.length}
                    </span>
                  ) : null}
                </Link>
              );
            })}
          </div>
        </div>

        <SignOutButton className="mt-4 flex h-11 w-full shrink-0 cursor-pointer items-center justify-center rounded-[10px] border-0 bg-[#f5eee2] px-5 text-base font-extrabold text-[#2a4637] hover:bg-white" />
      </nav>

      <main className="flex min-w-0 flex-[999_1_640px] flex-col gap-[22px] px-9 pt-7 pb-16">
        <div className="flex min-w-0 flex-col gap-1">
          <h1 className="m-0 font-(family-name:--font-dm-serif-display) text-[38px] leading-[1.05] font-normal">
            {title}
          </h1>
          <p className="m-0 text-[15px] font-semibold text-[#5b5047]">
            {activePane.intro}
          </p>
        </div>
        <CustomerPane tab={activePane.tab} user={user} />
      </main>
    </div>
  );
}
