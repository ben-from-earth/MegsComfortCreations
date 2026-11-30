import CustomerProfile from '@/profile/customer-profile';
import { requireAuthenticatedPageAccess } from 'lib/auth/page-access';
import { customerProfileTab } from 'lib/auth/profile-tabs';

type ProfilePageProps = {
  searchParams: Promise<{ tab?: string | string[] }>;
};

export default async function ProfilePage({ searchParams }: ProfilePageProps) {
  const [session, { tab }] = await Promise.all([
    requireAuthenticatedPageAccess(),
    searchParams,
  ]);

  return (
    <CustomerProfile
      tab={customerProfileTab(typeof tab === 'string' ? tab : undefined)}
      user={{
        name: session.user.name,
        email: session.user.email,
        orderUpdates: session.user.orderUpdates,
      }}
    />
  );
}
