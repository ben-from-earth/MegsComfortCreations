'use client';

import { useRouter } from 'next/navigation';
import { useState } from 'react';
import { Form, Formik } from 'formik';
import * as Yup from 'yup';
import {
  AuthTextField,
  PRIMARY_BUTTON_CLASS,
} from '@/components/shared/auth-fields';
import PaneStatusMessage, {
  PANE_CARD_CLASS,
  SAVE_FAILED_MESSAGE,
  type PaneStatus,
} from '@/profile/pane-status';
import { authClient } from 'lib/auth-client';
import { joinAccountName, splitAccountName } from 'lib/auth/account-name';

type ProfileDetailsValues = {
  firstName: string;
  lastName: string;
  email: string;
  phone: string;
};

const profileDetailsSchema = Yup.object({
  firstName: Yup.string().trim().required('Add your first name.'),
  lastName: Yup.string(),
});

export default function ProfileDetailsPane({
  name,
  email,
}: {
  name: string;
  email: string;
}) {
  const router = useRouter();
  const [status, setStatus] = useState<PaneStatus | null>(null);
  const { firstName, lastName } = splitAccountName(name);

  return (
    <Formik<ProfileDetailsValues>
      initialValues={{ firstName, lastName, email, phone: '' }}
      validationSchema={profileDetailsSchema}
      onSubmit={async (values) => {
        setStatus(null);
        const { error } = await authClient.updateUser({
          name: joinAccountName(values.firstName, values.lastName),
        });
        if (error) {
          setStatus({ tone: 'error', message: SAVE_FAILED_MESSAGE });
          return;
        }
        setStatus({ tone: 'success', message: 'Saved.' });
        router.refresh();
      }}
    >
      {({ isSubmitting }) => (
        <Form noValidate className={PANE_CARD_CLASS}>
          <div className="flex flex-wrap gap-4">
            <div className="min-w-0 flex-[1_1_200px]">
              <AuthTextField
                name="firstName"
                label="First name"
                autoComplete="given-name"
              />
            </div>
            <div className="min-w-0 flex-[1_1_200px]">
              <AuthTextField
                name="lastName"
                label="Last name"
                autoComplete="family-name"
              />
            </div>
          </div>
          <AuthTextField
            name="email"
            label="Email"
            type="email"
            readOnly
            hint="Changing your email sends a confirmation link to the new address."
          />
          <AuthTextField
            name="phone"
            label="Phone"
            type="tel"
            autoComplete="tel"
            hint="Optional. Only used if there's a problem with a delivery."
          />
          <div className="flex flex-wrap items-center gap-4">
            <button
              type="submit"
              disabled={isSubmitting}
              className={`${PRIMARY_BUTTON_CLASS} w-auto`}
            >
              Save changes
            </button>
            <PaneStatusMessage status={status} />
          </div>
        </Form>
      )}
    </Formik>
  );
}
