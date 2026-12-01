import {
  GENRE_NAME_MAX_LENGTH,
  cleanedGenreName,
  genreNameError,
} from 'lib/helpers/genre-name';

describe('genre names', () => {
  test('collapses extra spaces before the name is checked', () => {
    expect(cleanedGenreName('  Cozy   Mystery  ')).toBe('Cozy Mystery');
    expect(genreNameError(cleanedGenreName('  Cozy   Mystery  '))).toBeNull();
  });

  test('rejects an empty name, a too-long name, and the reserved filter name', () => {
    expect(genreNameError(cleanedGenreName('   '))).toBe('A genre needs a name.');
    const atLimit = 'a'.repeat(GENRE_NAME_MAX_LENGTH);
    expect(genreNameError(atLimit)).toBeNull();
    expect(genreNameError(`${atLimit}b`)).toBe(
      'A genre name can be at most 60 characters.',
    );
    expect(genreNameError(cleanedGenreName('  None  '))).toBe(
      'That name is reserved. Pick another.',
    );
  });
});
