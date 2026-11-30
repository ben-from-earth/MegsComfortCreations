import {
  adminProfileTab,
  adminProfileTabs,
  customerProfileTab,
  customerProfileTabs,
} from 'lib/auth/profile-tabs';

describe('profile tab from the URL', () => {
  test('defaults a customer to orders and an admin to dashboard', () => {
    expect(customerProfileTab(null)).toBe('orders');
    expect(customerProfileTab(undefined)).toBe('orders');
    expect(adminProfileTab(null)).toBe('dashboard');
  });

  test.each(customerProfileTabs)('keeps the customer tab %s', (tab) => {
    expect(customerProfileTab(tab)).toBe(tab);
  });

  test.each(adminProfileTabs)('keeps the admin tab %s', (tab) => {
    expect(adminProfileTab(tab)).toBe(tab);
  });

  test('falls back when the tab belongs to the other role', () => {
    expect(customerProfileTab('dashboard')).toBe('orders');
    expect(adminProfileTab('addresses')).toBe('dashboard');
  });

  test('falls back on an unknown tab', () => {
    expect(customerProfileTab('nope')).toBe('orders');
    expect(adminProfileTab('nope')).toBe('dashboard');
  });
});
