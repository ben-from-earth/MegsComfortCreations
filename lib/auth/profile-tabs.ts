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
  'listings',
  'finances',
  'stats',
  'templates',
  'genres',
  'details',
  'security',
] as const;

export type CustomerProfileTab = (typeof customerProfileTabs)[number];
export type AdminProfileTab = (typeof adminProfileTabs)[number];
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

export function profileTabHref(tab: CustomerProfileTab | AdminProfileTab) {
  return `/profile?tab=${tab}`;
}

export function adminProfileHref(
  tab: AdminProfileTab,
  searchParams: Record<string, string | string[] | undefined>,
) {
  const params = new URLSearchParams();
  params.set('tab', tab);
  for (const [key, value] of Object.entries(searchParams)) {
    if (key === 'tab' || value === undefined) continue;
    if (typeof value === 'string') {
      params.set(key, value);
    } else {
      for (const item of value) {
        params.append(key, item);
      }
    }
  }
  return `/profile?${params.toString()}`;
}
