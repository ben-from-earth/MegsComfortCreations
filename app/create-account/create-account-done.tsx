import Link from 'next/link';
import AccountStepper from '@/create-account/account-stepper';
import AuthCard from '@/components/shared/auth-card';
import {
  AUTH_INTRO_CLASS,
  AUTH_TITLE_CLASS,
  OUTLINED_BUTTON_CLASS,
  PRIMARY_BUTTON_CLASS,
} from '@/components/shared/auth-fields';

type CreateAccountDoneProps = {
  firstName: string;
  orderUpdates: boolean;
};

export default function CreateAccountDone({
  firstName,
  orderUpdates,
}: CreateAccountDoneProps) {
  return (
    <AuthCard
      noteHeading="Welcome in!"
      noteBody="So glad you're here. Happy reading."
    >
      <div className="flex flex-col gap-[22px]">
        <AccountStepper current={1} />
        <span
          aria-hidden="true"
          className="flex size-12 items-center justify-center rounded-full bg-[#24493b] text-2xl font-black text-[#f5eee2]"
        >
          ✓
        </span>
        <div className="flex flex-col gap-2">
          <h1 className={AUTH_TITLE_CLASS}>
            You&apos;re all set, {firstName || 'friend'}!
          </h1>
          <p className={AUTH_INTRO_CLASS}>
            Your account is ready and you&apos;re signed in.
          </p>
        </div>
        <ul className="m-0 flex flex-col gap-2 pl-5 text-[15px] leading-normal text-[#3a2f28]">
          <li>
            Your orders and their progress live under{' '}
            <strong>Your orders</strong>.
          </li>
          <li>Save an address now or at your first checkout.</li>
          <li>
            {orderUpdates
              ? 'Order updates are on, so you also get shipping and tracking emails. A receipt goes out with every order either way.'
              : 'A receipt goes out with every order. Turn on order updates anytime for shipping and tracking emails.'}
          </li>
        </ul>
        <div className="flex flex-wrap gap-3">
          <Link
            href="/shop"
            className={`${PRIMARY_BUTTON_CLASS} flex-[1_1_180px]`}
          >
            Browse the shop
          </Link>
          <Link
            href="/profile"
            className={`${OUTLINED_BUTTON_CLASS} flex-[1_1_180px]`}
          >
            Go to your profile
          </Link>
        </div>
      </div>
    </AuthCard>
  );
}
