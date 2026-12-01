import type { ReactNode } from 'react';
import ShopSidebar from '@/profile/shop-dashboard/shop-sidebar';
import type { AdminProfileTab } from 'lib/auth/profile-tabs';

export default function ShopFrame({
  activeTab,
  ownerFirstName,
  messageCount,
  children,
}: {
  activeTab: AdminProfileTab;
  ownerFirstName: string;
  messageCount: number;
  children: ReactNode;
}) {
  return (
    <div className="flex min-h-screen flex-wrap bg-[#f5eee2] font-(family-name:--font-nunito) text-[#1f1b18]">
      <ShopSidebar
        activeTab={activeTab}
        ownerFirstName={ownerFirstName}
        counts={{ messages: messageCount }}
      />
      <main className="flex min-w-0 flex-[999_1_640px] flex-col gap-[22px] px-9 pt-7 pb-16">
        {children}
      </main>
    </div>
  );
}
