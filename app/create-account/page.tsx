import { headers } from 'next/headers';
import { redirect } from 'next/navigation';
import CreateAccountDone from '@/create-account/create-account-done';
import CreateAccountForm from '@/create-account/create-account-form';
import { auth } from 'lib/auth';
import { splitAccountName } from 'lib/auth/account-name';

type CreateAccountPageProps = {
  searchParams: Promise<{ step?: string | string[] }>;
};

export default async function CreateAccountPage({
  searchParams,
}: CreateAccountPageProps) {
  const requestHeaders = await headers();
  const [session, { step }] = await Promise.all([
    auth.api.getSession({ headers: requestHeaders }),
    searchParams,
  ]);

  if (step === 'done') {
    if (!session) redirect('/create-account');
    return (
      <CreateAccountDone
        firstName={splitAccountName(session.user.name).firstName}
        orderUpdates={session.user.orderUpdates}
      />
    );
  }

  if (session) redirect('/profile');
  return <CreateAccountForm />;
}
