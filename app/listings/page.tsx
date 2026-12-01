import { redirect } from 'next/navigation';
import { adminProfileHref } from 'lib/auth/profile-tabs';

type ListingsPageProps = {
  searchParams: Promise<Record<string, string | string[] | undefined>>;
};

export default async function ListingsPage({ searchParams }: ListingsPageProps) {
  redirect(adminProfileHref('listings', await searchParams));
}
