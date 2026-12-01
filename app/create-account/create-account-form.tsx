'use client';

import Link from 'next/link';
import { useRouter } from 'next/navigation';
import { useState } from 'react';
import { Form, Formik, useFormikContext } from 'formik';
import * as Yup from 'yup';
import AccountStepper from '@/create-account/account-stepper';
import AuthCard from '@/components/shared/auth-card';
import {
  AUTH_INTRO_CLASS,
  AUTH_TITLE_CLASS,
  AuthCheckbox,
  AuthPasswordField,
  AuthTextField,
  PRIMARY_BUTTON_CLASS,
} from '@/components/shared/auth-fields';
import { authClient } from 'lib/auth-client';
import { joinAccountName } from 'lib/auth/account-name';
import {
  accountPasswordRules,
  accountPasswordSchema,
} from 'lib/auth/account-password';

type CreateAccountValues = {
  firstName: string;
  lastName: string;
  email: string;
  password: string;
  orderUpdates: boolean;
};

type SignUpError = 'existing-email' | 'failed';

const createAccountSchema = Yup.object({
  firstName: Yup.string().trim().required('Add your first name.'),
  lastName: Yup.string(),
  email: Yup.string()
    .trim()
    .required('Add your email.')
    .email("That doesn't look like an email address."),
  password: accountPasswordSchema,
  orderUpdates: Yup.boolean(),
});

export default function CreateAccountForm() {
  const router = useRouter();
  const [signUpError, setSignUpError] = useState<SignUpError | null>(null);

  return (
    <AuthCard
      noteHeading="Pull up a chair"
      noteBody="An account keeps every order, and how far along it is, in one cozy place."
    >
      <Formik<CreateAccountValues>
        initialValues={{
          firstName: '',
          lastName: '',
          email: '',
          password: '',
          orderUpdates: false,
        }}
        validationSchema={createAccountSchema}
        onSubmit={async (values) => {
          setSignUpError(null);
          const { error } = await authClient.signUp.email({
            name: joinAccountName(values.firstName, values.lastName),
            email: values.email.trim(),
            password: values.password,
            orderUpdates: values.orderUpdates,
          });
          if (error) {
            setSignUpError(
              error.code === 'USER_ALREADY_EXISTS_USE_ANOTHER_EMAIL'
                ? 'existing-email'
                : 'failed',
            );
            return;
          }
          router.replace('/create-account?step=done');
          router.refresh();
        }}
      >
        {({ isSubmitting }) => (
          <Form noValidate className="flex flex-col gap-[22px]">
            <AccountStepper current={0} />
            <div className="flex flex-col gap-2">
              <h1 className={AUTH_TITLE_CLASS}>Create an account</h1>
              <p className={AUTH_INTRO_CLASS}>
                Track your orders and see your order history in one place.
              </p>
            </div>
            {signUpError === 'existing-email' ? (
              <div
                role="alert"
                className="rounded-xl bg-[#fbefea] px-4 py-3 text-sm leading-normal font-bold text-[#9a3b26]"
              >
                There&apos;s already an account for this email.{' '}
                <Link href="/login" className="font-black text-[#9a3b26]">
                  Sign in
                </Link>{' '}
                instead, or reset your password from there.
              </div>
            ) : null}
            {signUpError === 'failed' ? (
              <div
                role="alert"
                className="rounded-xl bg-[#fbefea] px-4 py-3 text-sm leading-normal font-bold text-[#9a3b26]"
              >
                Couldn&apos;t create the account. Try again.
              </div>
            ) : null}
            <div className="flex flex-wrap gap-4">
              <div className="min-w-0 flex-[1_1_180px]">
                <AuthTextField
                  name="firstName"
                  label="First name"
                  autoComplete="given-name"
                />
              </div>
              <div className="min-w-0 flex-[1_1_180px]">
                <AuthTextField
                  name="lastName"
                  label={
                    <>
                      Last name{' '}
                      <span className="font-semibold text-[#6b645d]">
                        (optional)
                      </span>
                    </>
                  }
                  autoComplete="family-name"
                />
              </div>
            </div>
            <AuthTextField
              name="email"
              label="Email"
              type="email"
              autoComplete="email"
              placeholder="you@example.com"
              hint="Use the email you order with, so past and future orders show up in your account."
            />
            <div className="flex flex-col gap-2">
              <AuthPasswordField
                name="password"
                label="Password"
                autoComplete="new-password"
                describedBy="pw-rules"
              />
              <PasswordRules />
            </div>
            <AuthCheckbox name="orderUpdates">
              <span className="flex flex-col gap-0.5">
                <strong className="font-black">Get order updates</strong>
                <span className="text-[13px] leading-[1.45] font-semibold text-[#6b645d]">
                  Also email when an order ships, and for later tracking
                  updates. A receipt goes out with every order either way.
                </span>
              </span>
            </AuthCheckbox>
            <div className="flex flex-col gap-2">
              <button
                type="submit"
                disabled={isSubmitting}
                className={`${PRIMARY_BUTTON_CLASS} w-full`}
              >
                Create account
              </button>
              <p className="m-0 text-center text-[13px] font-semibold text-[#6b645d]">
                A receipt goes out with every order. The box adds shipping and
                tracking emails.
              </p>
            </div>
            <p className="m-0 text-sm font-semibold text-[#5b5047]">
              Already have an account?{' '}
              <Link href="/login" className="font-black text-[#24493b]">
                Sign in
              </Link>
            </p>
          </Form>
        )}
      </Formik>
    </AuthCard>
  );
}

function PasswordRules() {
  const { values, submitCount } = useFormikContext<CreateAccountValues>();

  return (
    <ul
      id="pw-rules"
      className="m-0 flex list-none flex-col gap-1 p-0 text-[13px] font-bold"
    >
      {accountPasswordRules.map((rule) => {
        const isMet = rule.test(values.password);
        const isFailed = !isMet && submitCount > 0;
        const mark = isMet ? '✓' : isFailed ? '✕' : '○';
        const tone = isMet
          ? 'text-[#24493b]'
          : isFailed
            ? 'text-[#c4452a]'
            : 'text-[#6b645d]';
        return (
          <li key={rule.id} className={`flex gap-2 ${tone}`}>
            <span className="w-3.5 flex-none text-center">{mark}</span>
            {rule.label}
          </li>
        );
      })}
    </ul>
  );
}
