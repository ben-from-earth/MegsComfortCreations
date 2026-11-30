export const customerProfileTabs = [
  'orders',
  'details',
  'addresses',
  'notifications',
  'security',
] as const;

export const adminProfileTabs = [
  'dashboard',
  'messages',
  'orders',
  'finances',
  'stats',
  'templates',
  'genres',
  'details',
  'security',
] as const;

export type CustomerProfileTab = (typeof customerProfileTabs)[number];
export type AdminProfileTab = (typeof adminProfileTabs)[number];
export type ProfileTab = CustomerProfileTab | AdminProfileTab;

const customerDefaultTab = 'orders' satisfies CustomerProfileTab;
const adminDefaultTab = 'dashboard' satisfies AdminProfileTab;

function allowedTab<T extends string>(
  tabs: readonly T[],
  raw: string | null | undefined,
  fallback: T,
): T {
  if (raw === null || raw === undefined) return fallback;
  for (const tab of tabs) {
    if (tab === raw) return tab;
  }
  return fallback;
}

export function customerProfileTab(
  raw: string | null | undefined,
): CustomerProfileTab {
  return allowedTab(customerProfileTabs, raw, customerDefaultTab);
}

export function adminProfileTab(
  raw: string | null | undefined,
): AdminProfileTab {
  return allowedTab(adminProfileTabs, raw, adminDefaultTab);
}

export function profileTab(
  role: string | null | undefined,
  raw: string | null | undefined,
): ProfileTab {
  return role === 'admin' ? adminProfileTab(raw) : customerProfileTab(raw);
}

export function profileTabHref(
  tab: ProfileTab,
  current?: URLSearchParams | string,
) {
  const params =
    current instanceof URLSearchParams
      ? new URLSearchParams(current)
      : new URLSearchParams(
          current?.startsWith('?') ? current.slice(1) : current,
        );
  params.set('tab', tab);
  return `?${params.toString()}`;
}
