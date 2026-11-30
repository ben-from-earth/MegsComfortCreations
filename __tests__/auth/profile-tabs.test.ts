import {
  adminProfileTabs,
  customerProfileTabs,
  profileTab,
  profileTabHref,
} from 'lib/auth/profile-tabs';

describe('profileTab', () => {
  test('defaults a customer to orders and an admin to dashboard', () => {
    expect(profileTab('user', null)).toBe('orders');
    expect(profileTab(null, undefined)).toBe('orders');
    expect(profileTab('admin', null)).toBe('dashboard');
  });

  test.each(customerProfileTabs)('keeps the customer tab %s', (tab) => {
    expect(profileTab('user', tab)).toBe(tab);
  });

  test.each(adminProfileTabs)('keeps the admin tab %s', (tab) => {
    expect(profileTab('admin', tab)).toBe(tab);
  });

  test('falls back when the tab belongs to the other role', () => {
    expect(profileTab('user', 'dashboard')).toBe('orders');
    expect(profileTab('admin', 'addresses')).toBe('dashboard');
  });

  test('falls back on an unknown tab', () => {
    expect(profileTab('user', 'nope')).toBe('orders');
    expect(profileTab('admin', 'nope')).toBe('dashboard');
  });
});

describe('profileTabHref', () => {
  test('sets tab and keeps the other params', () => {
    expect(profileTabHref('details', 'range=30')).toBe('?range=30&tab=details');
    expect(profileTabHref('security', '?tab=orders&q=1')).toBe(
      '?tab=security&q=1',
    );
  });
});
