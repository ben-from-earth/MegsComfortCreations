import { redirect } from 'next/navigation';
import { adminProfileHref } from 'lib/auth/profile-tabs';

type OrdersPageProps = {
  searchParams: Promise<Record<string, string | string[] | undefined>>;
};

export default async function OrdersPage({ searchParams }: OrdersPageProps) {
  redirect(adminProfileHref('orders', await searchParams));
}
