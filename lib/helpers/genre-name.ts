import { NO_GENRE_FILTER } from 'lib/constants/genre-filter';

export const GENRE_NAME_MAX_LENGTH = 60;

export function cleanedGenreName(raw: string) {
  return raw.trim().replace(/\s+/g, ' ');
}

export function genreNameError(name: string) {
  if (name.length < 1) {
    return 'A genre needs a name.';
  }
  if (name.length > GENRE_NAME_MAX_LENGTH) {
    return `A genre name can be at most ${GENRE_NAME_MAX_LENGTH} characters.`;
  }
  if (name.toLowerCase() === NO_GENRE_FILTER) {
    return 'That name is reserved. Pick another.';
  }
  return null;
}
