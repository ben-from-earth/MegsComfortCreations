import {
  accountInitials,
  joinAccountName,
  splitAccountName,
} from 'lib/auth/account-name';

describe('account names', () => {
  test('keeps a one-word name as the first name', () => {
    expect(splitAccountName('Meg')).toEqual({
      firstName: 'Meg',
      lastName: '',
    });
    expect(accountInitials('Meg')).toBe('M');
  });

  test('puts every word after the first into the last name', () => {
    expect(splitAccountName('Mary Ann Smith')).toEqual({
      firstName: 'Mary',
      lastName: 'Ann Smith',
    });
    expect(joinAccountName('Mary', 'Ann Smith')).toBe('Mary Ann Smith');
    expect(accountInitials('Mary Ann Smith')).toBe('MA');
  });

  test('drops an empty last name instead of leaving a trailing space', () => {
    expect(joinAccountName(' Meg ', '   ')).toBe('Meg');
    expect(splitAccountName(joinAccountName('Meg', ''))).toEqual({
      firstName: 'Meg',
      lastName: '',
    });
  });

  test('uses a question mark when the name is empty', () => {
    expect(accountInitials('')).toBe('?');
    expect(accountInitials('   ')).toBe('?');
  });
});
