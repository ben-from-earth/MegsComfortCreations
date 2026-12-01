'use client';

import { useRouter } from 'next/navigation';
import { authClient } from 'lib/auth-client';

export default function SignOutButton({ className }: { className: string }) {
  const router = useRouter();

  return (
    <button
      type="button"
      className={className}
      onClick={async () => {
        await authClient.signOut();
        router.replace('/');
        router.refresh();
      }}
    >
      Sign out
    </button>
  );
}
