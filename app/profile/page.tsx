import CustomerProfile from '@/profile/customer-profile';
import ShopDashboard from '@/profile/shop-dashboard/shop-dashboard';
import { requireAuthenticatedPageAccess } from 'lib/auth/page-access';
import { adminProfileTab, customerProfileTab } from 'lib/auth/profile-tabs';

type ProfilePageProps = {
  searchParams: Promise<{ tab?: string | string[] }>;
};

export default async function ProfilePage({ searchParams }: ProfilePageProps) {
  const [session, { tab }] = await Promise.all([
    requireAuthenticatedPageAccess(),
    searchParams,
  ]);
  const rawTab = typeof tab === 'string' ? tab : undefined;

  if (session.user.role === 'admin') {
    return (
      <ShopDashboard
        tab={adminProfileTab(rawTab)}
        owner={{ name: session.user.name, email: session.user.email }}
      />
    );
  }

  return (
    <CustomerProfile
      tab={customerProfileTab(rawTab)}
      user={{
        name: session.user.name,
        email: session.user.email,
        orderUpdates: session.user.orderUpdates,
      }}
    />
  );
}
