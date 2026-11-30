import { headers } from 'next/headers';
import { redirect } from 'next/navigation';
import SignInForm from '@/login/sign-in-form';
import { auth } from 'lib/auth';

export default async function LoginPage() {
  const session = await auth.api.getSession({ headers: await headers() });
  if (session) redirect('/profile');
  return <SignInForm />;
}
