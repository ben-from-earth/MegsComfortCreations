import { Suspense } from 'react';
import LoadingWidget from '@/components/shared/loading-widget';
import ShopFrame from '@/profile/shop-dashboard/shop-frame';
import { THREADS_NEEDING_REPLY } from '@/profile/shop-dashboard/sample-data';
import { splitAccountName } from 'lib/auth/account-name';
import { requireAdminPageAccess } from 'lib/auth/page-access';

export default async function ListingsLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  const session = await requireAdminPageAccess();
  const firstName = splitAccountName(session.user.name).firstName || 'Meg';

  return (
    <ShopFrame
      activeTab="listings"
      ownerFirstName={firstName}
      messageCount={THREADS_NEEDING_REPLY}
    >
      <Suspense fallback={<LoadingWidget message="Loading listings" />}>
        {children}
      </Suspense>
    </ShopFrame>
  );
}
