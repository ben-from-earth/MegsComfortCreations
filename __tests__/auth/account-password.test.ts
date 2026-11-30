import {
  accountPasswordRules,
  accountPasswordSchema,
} from 'lib/auth/account-password';

describe('accountPasswordSchema', () => {
  test('names the two rules the forms show', () => {
    expect(accountPasswordRules.map((rule) => rule.label)).toEqual([
      'At least 8 characters',
      'A letter and a number',
    ]);
  });

  test.each(['a1', 'abcdefgh', '12345678', ''])('rejects %p', async (value) => {
    await expect(accountPasswordSchema.validate(value)).rejects.toThrow(
      'At least 8 characters, with a letter and a number.',
    );
  });

  test('accepts a password that meets both rules', async () => {
    await expect(accountPasswordSchema.validate('abc12345')).resolves.toBe(
      'abc12345',
    );
  });
});
