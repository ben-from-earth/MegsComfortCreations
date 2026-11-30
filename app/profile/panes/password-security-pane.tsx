'use client';

import { useState } from 'react';
import { Form, Formik } from 'formik';
import * as Yup from 'yup';
import {
  AuthPasswordField,
  OUTLINED_BUTTON_CLASS,
  PRIMARY_BUTTON_CLASS,
} from '@/components/shared/auth-fields';
import PaneStatusMessage, {
  PANE_CARD_CLASS,
  SAVE_FAILED_MESSAGE,
  type PaneStatus,
} from '@/profile/pane-status';
import { authClient } from 'lib/auth-client';
import { accountPasswordSchema } from 'lib/auth/account-password';

type ChangePasswordValues = {
  currentPassword: string;
  newPassword: string;
};

const changePasswordSchema = Yup.object({
  currentPassword: Yup.string().required('Enter your current password.'),
  newPassword: accountPasswordSchema,
});

export default function PasswordSecurityPane() {
  const [passwordStatus, setPasswordStatus] = useState<PaneStatus | null>(
    null,
  );
  const [sessionsStatus, setSessionsStatus] = useState<PaneStatus | null>(
    null,
  );
  const [isRevoking, setIsRevoking] = useState(false);

  return (
    <div className="flex flex-col gap-6">
      <Formik<ChangePasswordValues>
        initialValues={{ currentPassword: '', newPassword: '' }}
        validationSchema={changePasswordSchema}
        onSubmit={async (values, { resetForm }) => {
          setPasswordStatus(null);
          const { error } = await authClient.changePassword({
            currentPassword: values.currentPassword,
            newPassword: values.newPassword,
          });
          if (error) {
            setPasswordStatus({
              tone: 'error',
              message:
                error.code === 'INVALID_PASSWORD'
                  ? "That current password isn't right."
                  : SAVE_FAILED_MESSAGE,
            });
            return;
          }
          resetForm();
          setPasswordStatus({ tone: 'success', message: 'Password updated.' });
        }}
      >
        {({ isSubmitting }) => (
          <Form noValidate className={PANE_CARD_CLASS}>
            <h3 className="m-0 text-lg font-black">Change password</h3>
            <AuthPasswordField
              name="currentPassword"
              label="Current password"
              autoComplete="current-password"
            />
            <AuthPasswordField
              name="newPassword"
              label="New password"
              autoComplete="new-password"
              hint="At least 8 characters, with a letter and a number."
            />
            <div className="flex flex-wrap items-center gap-4">
              <button
                type="submit"
                disabled={isSubmitting}
                className={`${PRIMARY_BUTTON_CLASS} w-auto`}
              >
                Update password
              </button>
              <PaneStatusMessage status={passwordStatus} />
            </div>
          </Form>
        )}
      </Formik>

      <div className={PANE_CARD_CLASS}>
        <div className="flex flex-col gap-1">
          <h3 className="m-0 text-lg font-black">
            Signed in on other devices?
          </h3>
          <p className="m-0 text-sm font-semibold text-[#6b645d]">
            Sign out everywhere except this browser.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-4">
          <button
            type="button"
            disabled={isRevoking}
            className={`${OUTLINED_BUTTON_CLASS} w-auto`}
            onClick={async () => {
              setIsRevoking(true);
              setSessionsStatus(null);
              const { error } = await authClient.revokeOtherSessions();
              setIsRevoking(false);
              setSessionsStatus(
                error
                  ? { tone: 'error', message: SAVE_FAILED_MESSAGE }
                  : {
                      tone: 'success',
                      message: 'Signed out of other devices.',
                    },
              );
            }}
          >
            Sign out other devices
          </button>
          <PaneStatusMessage status={sessionsStatus} />
        </div>
      </div>
    </div>
  );
}
