import { requireAdminPageAccess } from 'lib/auth/page-access';

export default async function OrdersLayout({
  children,
}: Readonly<{
  children: React.ReactNode;
}>) {
  await requireAdminPageAccess();
  return children;
}
