import * as Yup from 'yup';

type AccountPasswordRule = {
  id: 'length' | 'letter-and-number';
  label: string;
  test: (value: string) => boolean;
};

export const accountPasswordRules = [
  {
    id: 'length',
    label: 'At least 8 characters',
    test: (value: string) => value.length >= 8,
  },
  {
    id: 'letter-and-number',
    label: 'A letter and a number',
    test: (value: string) => /[A-Za-z]/.test(value) && /\d/.test(value),
  },
] satisfies readonly AccountPasswordRule[];

const ACCOUNT_PASSWORD_MESSAGE =
  'At least 8 characters, with a letter and a number.';

export const accountPasswordSchema = Yup.string().test(
  'account-password',
  ACCOUNT_PASSWORD_MESSAGE,
  (value) =>
    typeof value === 'string' &&
    accountPasswordRules.every((rule) => rule.test(value)),
);
