import Link from 'next/link';
import type { ReactNode } from 'react';
import SignOutButton from '@/profile/sign-out-button';
import { profileTabHref, type AdminProfileTab } from 'lib/auth/profile-tabs';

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

const ICONS = {
  dashboard: (
    <svg {...ICON_PROPS}>
      <rect x="4" y="4" width="7" height="7" rx="1.5" />
      <rect x="13" y="4" width="7" height="7" rx="1.5" />
      <rect x="4" y="13" width="7" height="7" rx="1.5" />
      <rect x="13" y="13" width="7" height="7" rx="1.5" />
    </svg>
  ),
  messages: (
    <svg {...ICON_PROPS}>
      <path d="M5 5h14a1 1 0 0 1 1 1v10a1 1 0 0 1-1 1H10l-4 3v-3H5a1 1 0 0 1-1-1V6a1 1 0 0 1 1-1z" />
    </svg>
  ),
  orders: (
    <svg {...ICON_PROPS}>
      <path d="M5 7h14l-1.2 12.2a1 1 0 0 1-1 .8H7.2a1 1 0 0 1-1-.8z" />
      <path d="M9 7a3 3 0 0 1 6 0" />
    </svg>
  ),
  listings: (
    <svg {...ICON_PROPS}>
      <path d="M4 12.5V5a1 1 0 0 1 1-1h7.5L20 11.5 12.5 19z" />
      <circle cx="8.5" cy="8.5" r="1.5" />
    </svg>
  ),
  finances: (
    <svg {...ICON_PROPS}>
      <rect x="3" y="6" width="18" height="12" rx="2" />
      <circle cx="12" cy="12" r="2.5" />
    </svg>
  ),
  stats: (
    <svg {...ICON_PROPS}>
      <path d="M5 20V11" />
      <path d="M12 20V5" />
      <path d="M19 20v-6" />
    </svg>
  ),
  templates: (
    <svg {...ICON_PROPS}>
      <rect x="4" y="4" width="16" height="16" rx="2" />
      <path d="M4 10h16" />
      <path d="M10 10v10" />
    </svg>
  ),
  genres: (
    <svg {...ICON_PROPS}>
      <path d="M7 7h.01" />
      <path d="M4 12.5V5a1 1 0 0 1 1-1h7.5L20 11.5 12.5 19z" />
    </svg>
  ),
  details: (
    <svg {...ICON_PROPS}>
      <circle cx="12" cy="8" r="4" />
      <path d="M4 21c1.5-4 4.5-6 8-6s6.5 2 8 6" />
    </svg>
  ),
  security: (
    <svg {...ICON_PROPS}>
      <rect x="5" y="11" width="14" height="9" rx="2" />
      <path d="M8 11V8a4 4 0 0 1 8 0v3" />
    </svg>
  ),
} satisfies Record<string, ReactNode>;

type SidebarItem = {
  tab: AdminProfileTab;
  label: string;
  icon: ReactNode;
  badge?: 'messages' | 'soon';
};

type SidebarGroup = { title: string | null; items: readonly SidebarItem[] };

const GROUPS: readonly SidebarGroup[] = [
  {
    title: null,
    items: [
      {
        tab: 'dashboard',
        label: 'Dashboard',
        icon: ICONS.dashboard,
      },
      {
        tab: 'messages',
        label: 'Messages',
        icon: ICONS.messages,
        badge: 'messages',
      },
      {
        tab: 'orders',
        label: 'Orders',
        icon: ICONS.orders,
      },
      {
        tab: 'listings',
        label: 'Listings',
        icon: ICONS.listings,
      },
      { tab: 'finances', label: 'Finances', icon: ICONS.finances },
      { tab: 'stats', label: 'Stats', icon: ICONS.stats },
    ],
  },
  {
    title: 'Admin tools',
    items: [
      {
        tab: 'templates',
        label: 'Edit templates',
        icon: ICONS.templates,
        badge: 'soon',
      },
      {
        tab: 'genres',
        label: 'Edit genres',
        icon: ICONS.genres,
      },
    ],
  },
  {
    title: 'Settings',
    items: [
      {
        tab: 'details',
        label: 'Profile details',
        icon: ICONS.details,
      },
      {
        tab: 'security',
        label: 'Password & security',
        icon: ICONS.security,
      },
    ],
  },
];

const ITEM_CLASS =
  'flex h-[42px] items-center gap-3 rounded-[10px] px-3 text-sm font-extrabold no-underline';

function ItemBadge({
  badge,
  counts,
}: {
  badge: 'messages' | 'soon';
  counts: SidebarCounts;
}) {
  if (badge === 'soon') {
    return (
      <span className="rounded-full bg-[rgba(245,238,226,.15)] px-2 py-0.5 text-[10px] font-black tracking-[0.8px] uppercase">
        Soon
      </span>
    );
  }
  if (counts.messages === 0) return null;
  return (
    <span className="inline-flex h-5 min-w-5 items-center justify-center rounded-full bg-[#c4452a] px-1.5 text-[11px] font-black text-white">
      {counts.messages}
    </span>
  );
}

type SidebarCounts = { messages: number };

export default function ShopSidebar({
  activeTab,
  ownerFirstName,
  counts,
}: {
  activeTab: AdminProfileTab;
  ownerFirstName: string;
  counts: SidebarCounts;
}) {
  return (
    <nav
      aria-label="Shop manager"
      className="flex w-full flex-col bg-[#24493b] px-3.5 pt-6 pb-4 text-[#f5eee2] md:sticky md:top-0 md:h-dvh md:w-[260px] md:max-w-[260px] md:shrink-0 md:self-start"
    >
      <div className="flex min-h-0 flex-1 flex-col gap-[18px] md:overflow-y-auto">
      <div className="flex items-center gap-3 px-2">
        <span
          aria-hidden="true"
          className="flex size-10 flex-none items-center justify-center rounded-full bg-[#f5eee2] font-(family-name:--font-dm-serif-display) text-xl text-[#24493b]"
        >
          {ownerFirstName.charAt(0).toUpperCase()}
        </span>
        <span className="flex min-w-0 flex-col">
          <span className="truncate text-[15px] font-black">
            {ownerFirstName}
          </span>
          <span className="text-xs font-bold text-[#b8c4a7]">Shop manager</span>
        </span>
      </div>

      {GROUPS.map((group) => (
        <div key={group.title ?? 'main'} className="flex flex-col gap-1">
          {group.title ? (
            <p className="m-0 mb-1 px-3 text-[11px] font-black tracking-[1.6px] text-[#9fb39a] uppercase">
              {group.title}
            </p>
          ) : null}
          {group.items.map((item) => {
            const isActive = item.tab === activeTab;
            return (
              <Link
                key={item.tab}
                href={profileTabHref(item.tab)}
                aria-current={isActive ? 'page' : undefined}
                className={`${ITEM_CLASS} ${isActive ? 'bg-[#f5eee2] text-[#24493b]' : 'text-[#f5eee2] hover:bg-[rgba(245,238,226,.08)]'}`}
              >
                {item.icon}
                <span className="min-w-0 flex-1">{item.label}</span>
                {item.badge ? (
                  <ItemBadge badge={item.badge} counts={counts} />
                ) : null}
              </Link>
            );
          })}
        </div>
      ))}
      </div>

      <SignOutButton className="mt-4 flex h-11 w-full shrink-0 cursor-pointer items-center justify-center rounded-[10px] border-0 bg-[#f5eee2] px-5 text-base font-extrabold text-[#2a4637] hover:bg-white" />
    </nav>
  );
}
