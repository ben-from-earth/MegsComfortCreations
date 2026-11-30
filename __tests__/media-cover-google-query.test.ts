import axios from 'axios';
import { getMediaCovers } from 'lib/trpc/routers/collect/actions/get-media-covers';
import type { MediaType } from 'lib/constants/media-types';

jest.mock('axios', () => ({
  __esModule: true,
  default: {
    get: jest.fn(),
  },
}));

const axiosGet = jest.mocked(axios.get);
const coverTypes = [
  'book',
  'movie',
  'videoGame',
] as const satisfies readonly Exclude<MediaType, 'album'>[];

describe('getMediaCovers', () => {
  const originalKey = process.env.GOOGLE_SEARCH_API_KEY;
  const originalCx = process.env.GOOGLE_SEARCH_CX;

  beforeEach(() => {
    process.env.GOOGLE_SEARCH_API_KEY = 'test-key';
    process.env.GOOGLE_SEARCH_CX = 'test-cx';
    axiosGet.mockReset();
  });

  afterAll(() => {
    if (originalKey === undefined) {
      delete process.env.GOOGLE_SEARCH_API_KEY;
    } else {
      process.env.GOOGLE_SEARCH_API_KEY = originalKey;
    }
    if (originalCx === undefined) {
      delete process.env.GOOGLE_SEARCH_CX;
    } else {
      process.env.GOOGLE_SEARCH_CX = originalCx;
    }
  });

  test.each(coverTypes)(
    'counts one Google request for a %s cover search',
    async (type) => {
      axiosGet.mockResolvedValue({
        data: { items: [{ link: 'https://covers.example/one.jpg' }] },
      });
      const recordGoogleQuery = jest.fn().mockResolvedValue(undefined);

      const images = await getMediaCovers(
        'Dune',
        'Frank Herbert',
        type,
        type === 'movie' ? 'dvd' : undefined,
        recordGoogleQuery,
      );

      expect(axiosGet).toHaveBeenCalledTimes(1);
      expect(recordGoogleQuery).toHaveBeenCalledTimes(1);
      expect(images[0]).toBe('https://covers.example/one.jpg');
    },
  );

  test('counts a Google request that fails', async () => {
    axiosGet.mockRejectedValue(new Error('quota'));
    const recordGoogleQuery = jest.fn().mockResolvedValue(undefined);

    await expect(
      getMediaCovers(
        'Dune',
        undefined,
        'videoGame',
        undefined,
        recordGoogleQuery,
      ),
    ).rejects.toThrow('quota');
    expect(recordGoogleQuery).toHaveBeenCalledTimes(1);
  });

  test('does not count when the Google request is not sent', async () => {
    delete process.env.GOOGLE_SEARCH_API_KEY;
    delete process.env.GOOGLE_SEARCH_CX;
    const recordGoogleQuery = jest.fn().mockResolvedValue(undefined);

    await expect(
      getMediaCovers('Dune', undefined, 'movie', 'dvd', recordGoogleQuery),
    ).rejects.toThrow('Google Custom Search API key or CX not set');
    expect(axiosGet).not.toHaveBeenCalled();
    expect(recordGoogleQuery).not.toHaveBeenCalled();
  });
});
