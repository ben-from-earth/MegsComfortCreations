export type AccountName = {
  firstName: string;
  lastName: string;
};

function nameWords(name: string) {
  return name.trim().split(/\s+/).filter((word) => word.length > 0);
}

export function splitAccountName(name: string): AccountName {
  const [firstName = '', ...rest] = nameWords(name);
  return { firstName, lastName: rest.join(' ') };
}

export function joinAccountName(firstName: string, lastName: string) {
  const first = firstName.trim();
  const last = lastName.trim();
  if (last.length === 0) return first;
  return `${first} ${last}`;
}

export function accountInitials(name: string) {
  const initials = nameWords(name)
    .slice(0, 2)
    .map((word) => word.charAt(0).toUpperCase())
    .join('');
  return initials.length > 0 ? initials : '?';
}
