'use client';

import { Suspense, useState, useSyncExternalStore } from 'react';
import LoadingWidget from '@/components/shared/loading-widget';
import ListingsManager from '@/listings/listings-manager';
import OrdersManager from '@/orders/orders-manager';
import PasswordSecurityPane from '@/profile/panes/password-security-pane';
import ProfileDetailsPane from '@/profile/panes/profile-details-pane';
import ComingSoonPane from '@/profile/shop-dashboard/coming-soon-pane';
import DashboardPane from '@/profile/shop-dashboard/dashboard-pane';
import DateRangeControl from '@/profile/shop-dashboard/date-range-control';
import FinancesPane from '@/profile/shop-dashboard/finances-pane';
import GenresPane from '@/profile/shop-dashboard/genres-pane';
import MessagesPane from '@/profile/shop-dashboard/messages-pane';
import {
  DEFAULT_DATE_RANGE,
  THREADS_NEEDING_REPLY,
  type DateRange,
} from '@/profile/shop-dashboard/sample-data';
import ShopFrame from '@/profile/shop-dashboard/shop-frame';
import StatsPane from '@/profile/shop-dashboard/stats-pane';
import { splitAccountName } from 'lib/auth/account-name';
import type { AdminProfileTab } from 'lib/auth/profile-tabs';

type ShopOwner = {
  name: string;
  email: string;
};

const PANE_COPY = {
  dashboard: { title: '' },
  messages: {
    title: 'Messages',
  },
  orders: {
    title: 'Orders',
  },
  listings: {
    title: 'Listings',
  },
  finances: {
    title: 'Finances',
  },
  stats: { title: 'Stats' },
  templates: {
    title: 'Edit Print Templates',
  },
  genres: {
    title: 'Edit Genres',
  },
  details: {
    title: 'Profile details',
  },
  security: {
    title: 'Password & security',
  },
} satisfies Record<AdminProfileTab, { title: string }>;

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
      return (
        <Suspense fallback={<LoadingWidget message="Loading orders" />}>
          <OrdersManager />
        </Suspense>
      );
    case 'listings':
      return (
        <Suspense fallback={<LoadingWidget message="Loading listings" />}>
          <ListingsManager />
        </Suspense>
      );
    case 'details':
      return <ProfileDetailsPane name={owner.name} email={owner.email} />;
    case 'security':
      return <PasswordSecurityPane />;
    case 'templates':
      return (
        <ComingSoonPane description="Manage the print templates the Collector uses to build PNGs: sizes, bleed and layout per media type." />
      );
    case 'genres':
      return <GenresPane />;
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
    <ShopFrame
      activeTab={tab}
      ownerFirstName={firstName}
      messageCount={THREADS_NEEDING_REPLY}
    >
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div className="flex min-w-0 flex-col gap-1">
          <h1 className="m-0 font-(family-name:--font-dm-serif-display) text-[38px] leading-[1.05] font-normal">
            {title}
          </h1>
        </div>
        {RANGE_TABS.has(tab) ? (
          <DateRangeControl value={range} onChange={setRange} />
        ) : null}
      </div>
      <DashboardPaneBody tab={tab} owner={owner} range={range} />
    </ShopFrame>
  );
}
