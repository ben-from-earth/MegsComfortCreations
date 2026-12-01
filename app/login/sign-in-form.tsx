'use client';

import Link from 'next/link';
import { useRouter } from 'next/navigation';
import { useState } from 'react';
import { Form, Formik } from 'formik';
import * as Yup from 'yup';
import AuthCard from '@/components/shared/auth-card';
import {
  AUTH_INTRO_CLASS,
  AUTH_TITLE_CLASS,
  AuthCheckbox,
  AuthPasswordField,
  AuthTextField,
  OUTLINED_BUTTON_CLASS,
  PRIMARY_BUTTON_CLASS,
  TEXT_BUTTON_CLASS,
} from '@/components/shared/auth-fields';
import { authClient } from 'lib/auth-client';
import {
  emailDeliveryConfigured,
  requestPasswordResetEmail,
} from 'lib/auth/outbound-email';

type SignInValues = {
  email: string;
  password: string;
  rememberMe: boolean;
};

type ResetValues = {
  email: string;
};

const signInSchema = Yup.object({
  email: Yup.string().trim().required('Enter your email address.'),
  password: Yup.string().required('Enter your password.'),
  rememberMe: Yup.boolean(),
});

const resetSchema = Yup.object({
  email: Yup.string().trim().required('Enter your email address.'),
});

type Screen =
  | { name: 'sign-in' }
  | { name: 'forgot'; email: string }
  | { name: 'sent'; email: string };

export default function SignInForm() {
  const [screen, setScreen] = useState<Screen>({ name: 'sign-in' });
  const showForgot = (email: string) =>
    setScreen({ name: 'forgot', email: email.trim() });
  const backToSignIn = () => setScreen({ name: 'sign-in' });

  if (screen.name === 'sign-in') {
    return (
      <AuthCard
        noteHeading="Welcome!"
        noteBody="Track your orders, keep your addresses handy, and pick up where you left off."
      >
        <SignInPane onForgot={showForgot} />
      </AuthCard>
    );
  }

  return (
    <AuthCard
      noteHeading="It happens!"
      noteBody="We'll get you back to your bookshelf in a minute."
    >
      {screen.name === 'forgot' ? (
        <ForgotPane
          initialEmail={screen.email}
          onBack={backToSignIn}
          onSent={(email) => setScreen({ name: 'sent', email })}
        />
      ) : (
        <ResetSentPane email={screen.email} onBack={backToSignIn} />
      )}
    </AuthCard>
  );
}

function SignInPane({ onForgot }: { onForgot: (email: string) => void }) {
  const router = useRouter();
  const [hasSignInError, setHasSignInError] = useState(false);

  return (
    <Formik<SignInValues>
      initialValues={{ email: '', password: '', rememberMe: true }}
      validationSchema={signInSchema}
      onSubmit={async (values) => {
        setHasSignInError(false);
        const { error } = await authClient.signIn.email({
          email: values.email.trim(),
          password: values.password,
          rememberMe: values.rememberMe,
          callbackURL: '/profile',
        });
        if (error) {
          setHasSignInError(true);
          return;
        }
        router.replace('/profile');
        router.refresh();
      }}
    >
      {({ values, isSubmitting }) => (
        <Form noValidate className="flex flex-col gap-[22px]">
          <h1 className={AUTH_TITLE_CLASS}>Sign in</h1>
          {hasSignInError ? (
            <div
              role="alert"
              className="rounded-xl bg-[#fbefea] px-4 py-3 text-sm leading-normal font-bold text-[#9a3b26]"
            >
              That email and password don&apos;t match. Try again, or{' '}
              <button
                type="button"
                onClick={() => onForgot(values.email)}
                className="cursor-pointer border-0 bg-transparent p-0 font-black text-[#9a3b26] underline"
              >
                reset your password
              </button>
              .
            </div>
          ) : null}
          <AuthTextField
            name="email"
            label="Email"
            type="email"
            autoComplete="email"
            placeholder="you@example.com"
          />
          <AuthPasswordField
            name="password"
            label="Password"
            autoComplete="current-password"
            labelAside={
              <button
                type="button"
                onClick={() => onForgot(values.email)}
                className={TEXT_BUTTON_CLASS}
              >
                Forgot password?
              </button>
            }
          />
          <AuthCheckbox name="rememberMe">
            Keep me signed in on this device
          </AuthCheckbox>
          <button
            type="submit"
            disabled={isSubmitting}
            className={`${PRIMARY_BUTTON_CLASS} w-full`}
          >
            Sign in
          </button>
          <div className="flex items-center gap-3 text-[13px] font-extrabold text-[#6b645d]">
            <span aria-hidden="true" className="h-px flex-1 bg-[#e3d8c6]" />
            New here?
            <span aria-hidden="true" className="h-px flex-1 bg-[#e3d8c6]" />
          </div>
          <Link href="/create-account" className={`${OUTLINED_BUTTON_CLASS} w-full`}>
            Create an account
          </Link>
          <p className="m-0 text-[13px] leading-normal font-semibold text-[#6b645d]">
            Owning an account allows you to track your orders and order history.
            No notifications or emails (besides order confirmation) will be sent
            to you without explicitly opting in to receive them. You may also
            checkout as a guest.
          </p>
        </Form>
      )}
    </Formik>
  );
}

function BackToSignInButton({ onBack }: { onBack: () => void }) {
  return (
    <button
      type="button"
      onClick={onBack}
      className={`${TEXT_BUTTON_CLASS} self-start`}
    >
      ← Back to sign in
    </button>
  );
}

function ForgotPane({
  initialEmail,
  onBack,
  onSent,
}: {
  initialEmail: string;
  onBack: () => void;
  onSent: (email: string) => void;
}) {
  return (
    <Formik<ResetValues>
      initialValues={{ email: initialEmail }}
      validationSchema={resetSchema}
      onSubmit={(values) => {
        requestPasswordResetEmail();
        onSent(values.email.trim());
      }}
    >
      {({ isSubmitting }) => (
        <Form noValidate className="flex flex-col gap-[22px]">
          <BackToSignInButton onBack={onBack} />
          <div className="flex flex-col gap-2">
            <h1 className={AUTH_TITLE_CLASS}>Reset your password</h1>
            <p className={AUTH_INTRO_CLASS}>
              Enter your email and we&apos;ll send you a link to choose a new
              one.
            </p>
          </div>
          <AuthTextField
            name="email"
            label="Email"
            type="email"
            autoComplete="email"
            placeholder="you@example.com"
          />
          <button
            type="submit"
            disabled={isSubmitting}
            className={`${PRIMARY_BUTTON_CLASS} w-full`}
          >
            Send reset link
          </button>
        </Form>
      )}
    </Formik>
  );
}

function ResetSentPane({
  email,
  onBack,
}: {
  email: string;
  onBack: () => void;
}) {
  return (
    <div className="flex flex-col gap-[22px]">
      <BackToSignInButton onBack={onBack} />
      <div role="status" className="flex flex-col gap-3">
        <h1 className={AUTH_TITLE_CLASS}>Check your inbox</h1>
        <p className={AUTH_INTRO_CLASS}>
          If an account uses <strong className="text-[#1f1b18]">{email}</strong>
          , a reset link is on its way. It works for 1 hour.
        </p>
        {emailDeliveryConfigured ? null : (
          <p className="m-0 text-[13px] font-semibold text-[#6b645d]">
            Email delivery isn&apos;t connected yet, so no link was sent.
          </p>
        )}
      </div>
      <button
        type="button"
        onClick={() => requestPasswordResetEmail()}
        className={`${TEXT_BUTTON_CLASS} self-start`}
      >
        Didn&apos;t get it? Send again
      </button>
    </div>
  );
}
