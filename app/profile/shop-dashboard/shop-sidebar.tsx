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
  collector: (
    <svg {...ICON_PROPS}>
      <path d="M4 5h5v14H4z" />
      <path d="M10 5h4v14h-4z" />
      <path d="M15.5 6.2l3.8-1 3 13.6-3.8 1z" />
    </svg>
  ),
  library: (
    <svg {...ICON_PROPS}>
      <path d="M5 4h10a3 3 0 0 1 3 3v13H8a3 3 0 0 1-3-3z" />
      <path d="M5 17a3 3 0 0 1 3-3h10" />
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

type SidebarItem =
  | {
      kind: 'tab';
      tab: AdminProfileTab;
      label: string;
      icon: ReactNode;
      badge?: 'messages' | 'orders' | 'soon';
    }
  | { kind: 'link'; href: string; label: string; icon: ReactNode };

type SidebarGroup = { title: string | null; items: readonly SidebarItem[] };

const GROUPS: readonly SidebarGroup[] = [
  {
    title: null,
    items: [
      {
        kind: 'tab',
        tab: 'dashboard',
        label: 'Dashboard',
        icon: ICONS.dashboard,
      },
      {
        kind: 'tab',
        tab: 'messages',
        label: 'Messages',
        icon: ICONS.messages,
        badge: 'messages',
      },
      {
        kind: 'tab',
        tab: 'orders',
        label: 'Orders',
        icon: ICONS.orders,
        badge: 'orders',
      },
      {
        kind: 'link',
        href: '/listings',
        label: 'Listings',
        icon: ICONS.listings,
      },
      { kind: 'tab', tab: 'finances', label: 'Finances', icon: ICONS.finances },
      { kind: 'tab', tab: 'stats', label: 'Stats', icon: ICONS.stats },
    ],
  },
  {
    title: 'Make',
    items: [
      {
        kind: 'link',
        href: '/mediacollector',
        label: 'Collector',
        icon: ICONS.collector,
      },
      { kind: 'link', href: '/library', label: 'Library', icon: ICONS.library },
    ],
  },
  {
    title: 'Admin tools',
    items: [
      {
        kind: 'tab',
        tab: 'templates',
        label: 'Edit templates',
        icon: ICONS.templates,
        badge: 'soon',
      },
      {
        kind: 'tab',
        tab: 'genres',
        label: 'Edit genres',
        icon: ICONS.genres,
        badge: 'soon',
      },
    ],
  },
  {
    title: 'Settings',
    items: [
      {
        kind: 'tab',
        tab: 'details',
        label: 'Profile details',
        icon: ICONS.details,
      },
      {
        kind: 'tab',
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
  badge: 'messages' | 'orders' | 'soon';
  counts: SidebarCounts;
}) {
  if (badge === 'soon') {
    return (
      <span className="rounded-full bg-[rgba(245,238,226,.15)] px-2 py-0.5 text-[10px] font-black tracking-[0.8px] uppercase">
        Soon
      </span>
    );
  }
  const count = counts[badge];
  if (count === 0) return null;
  return (
    <span
      className={`inline-flex h-5 min-w-5 items-center justify-center rounded-full px-1.5 text-[11px] font-black ${badge === 'messages' ? 'bg-[#c4452a] text-white' : 'bg-[#f6a27e] text-[#1f1b18]'}`}
    >
      {count}
    </span>
  );
}

type SidebarCounts = { messages: number; orders: number };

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
      className="flex flex-[1_1_240px] flex-col gap-[18px] bg-[#24493b] px-3.5 pt-6 pb-7 text-[#f5eee2] md:max-w-[260px]"
    >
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
            if (item.kind === 'link') {
              return (
                <Link
                  key={item.href}
                  href={item.href}
                  className={`${ITEM_CLASS} text-[#f5eee2] hover:bg-[rgba(245,238,226,.08)]`}
                >
                  {item.icon}
                  <span className="min-w-0 flex-1">{item.label}</span>
                </Link>
              );
            }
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

      <SignOutButton className="mt-auto flex h-11 cursor-pointer items-center justify-center rounded-[10px] border border-[rgba(245,238,226,.3)] bg-transparent text-sm font-black text-[#f5eee2] hover:bg-[rgba(245,238,226,.08)]" />
    </nav>
  );
}
