'use client';

import { useState, useSyncExternalStore } from 'react';
import PasswordSecurityPane from '@/profile/panes/password-security-pane';
import ProfileDetailsPane from '@/profile/panes/profile-details-pane';
import ComingSoonPane from '@/profile/shop-dashboard/coming-soon-pane';
import DashboardPane from '@/profile/shop-dashboard/dashboard-pane';
import DateRangeControl from '@/profile/shop-dashboard/date-range-control';
import FinancesPane from '@/profile/shop-dashboard/finances-pane';
import MessagesPane from '@/profile/shop-dashboard/messages-pane';
import OrdersPane from '@/profile/shop-dashboard/orders-pane';
import {
  DEFAULT_DATE_RANGE,
  SAMPLE_SHOP_ORDERS,
  THREADS_NEEDING_REPLY,
  type DateRange,
} from '@/profile/shop-dashboard/sample-data';
import ShopSidebar from '@/profile/shop-dashboard/shop-sidebar';
import StatsPane from '@/profile/shop-dashboard/stats-pane';
import { splitAccountName } from 'lib/auth/account-name';
import type { AdminProfileTab } from 'lib/auth/profile-tabs';

export type ShopOwner = {
  name: string;
  email: string;
};

const PANE_COPY = {
  dashboard: { title: '', subtitle: "Here's how the shop is doing." },
  messages: {
    title: 'Messages',
    subtitle: 'Customer conversations, with their order right beside them.',
  },
  orders: {
    title: 'Orders',
    subtitle: 'What to make next, sorted by ship-by date.',
  },
  finances: {
    title: 'Finances',
    subtitle: "Money in, money out, and what's left.",
  },
  stats: { title: 'Stats', subtitle: "Visits, orders and what's selling." },
  templates: {
    title: 'Edit templates',
    subtitle: 'Manage the print templates the Collector uses.',
  },
  genres: {
    title: 'Edit genres',
    subtitle: 'Genres used in the Collector and Library.',
  },
  details: {
    title: 'Profile details',
    subtitle: 'Your name and how to reach you.',
  },
  security: {
    title: 'Password & security',
    subtitle: 'Change your password or sign out of other devices.',
  },
} satisfies Record<AdminProfileTab, { title: string; subtitle: string }>;

function greetingForHour(hour: number) {
  if (hour < 12) return 'Good morning';
  if (hour < 17) return 'Good afternoon';
  return 'Good evening';
}

const subscribeToNothing = () => () => {};

function useLocalGreeting() {
  return useSyncExternalStore(
    subscribeToNothing,
    () => greetingForHour(new Date().getHours()),
    () => 'Hello',
  );
}

const RANGE_TABS = new Set<AdminProfileTab>(['dashboard', 'finances', 'stats']);

function DashboardPaneBody({
  tab,
  owner,
  range,
}: {
  tab: AdminProfileTab;
  owner: ShopOwner;
  range: DateRange;
}) {
  switch (tab) {
    case 'dashboard':
      return <DashboardPane range={range} />;
    case 'finances':
      return <FinancesPane range={range} />;
    case 'stats':
      return <StatsPane range={range} />;
    case 'messages':
      return <MessagesPane />;
    case 'orders':
      return <OrdersPane />;
    case 'details':
      return <ProfileDetailsPane name={owner.name} email={owner.email} />;
    case 'security':
      return <PasswordSecurityPane />;
    case 'templates':
      return (
        <ComingSoonPane description="Manage the print templates the Collector uses to build PNGs: sizes, bleed and layout per media type." />
      );
    case 'genres':
      return (
        <ComingSoonPane description="Add, rename, merge or hide genres used in the Collector and Library." />
      );
  }
}

export default function ShopDashboard({
  tab,
  owner,
}: {
  tab: AdminProfileTab;
  owner: ShopOwner;
}) {
  const greeting = useLocalGreeting();
  const [range, setRange] = useState<DateRange>(DEFAULT_DATE_RANGE);
  const firstName = splitAccountName(owner.name).firstName || 'Meg';
  const copy = PANE_COPY[tab];
  const title = tab === 'dashboard' ? `${greeting}, ${firstName}` : copy.title;

  return (
    <div className="flex min-h-screen flex-wrap bg-[#f5eee2] font-(family-name:--font-nunito) text-[#1f1b18]">
      <ShopSidebar
        activeTab={tab}
        ownerName={firstName}
        counts={{
          messages: THREADS_NEEDING_REPLY,
          orders: SAMPLE_SHOP_ORDERS.length,
        }}
      />
      <main className="flex min-w-0 flex-[999_1_640px] flex-col gap-[22px] px-9 pt-7 pb-16">
        <div className="flex flex-wrap items-start justify-between gap-4">
          <div className="flex min-w-0 flex-col gap-1">
            <h1 className="m-0 font-(family-name:--font-dm-serif-display) text-[38px] leading-[1.05] font-normal">
              {title}
            </h1>
            <p className="m-0 text-[15px] font-semibold text-[#5b5047]">
              {copy.subtitle}
            </p>
          </div>
          {RANGE_TABS.has(tab) ? (
            <DateRangeControl value={range} onChange={setRange} />
          ) : null}
        </div>
        <DashboardPaneBody tab={tab} owner={owner} range={range} />
      </main>
    </div>
  );
}
