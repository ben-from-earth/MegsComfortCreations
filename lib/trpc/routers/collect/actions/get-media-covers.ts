import { type MediaType } from 'lib/constants/media-types';

type GoogleCoverMediaType = Exclude<MediaType, 'album'>;
import {
  MOVIE_FORMAT_OPTIONS,
  type MovieFormat,
} from 'lib/constants/movie-formats';
import axios from 'axios';

export function mediaCoverSearchQuery(
  title: string,
  author: string | undefined,
  type: GoogleCoverMediaType,
  movieFormat?: MovieFormat,
) {
  if (type === 'movie') {
    const token =
      MOVIE_FORMAT_OPTIONS.find(
        (option) => option.value === (movieFormat ?? 'dvd'),
      )?.searchToken ?? 'dvd';
    return `${title} movie full ${token} cover`;
  }
  if (type === 'videoGame') {
    const consoleName = author?.trim();
    return consoleName
      ? `${title} ${consoleName} cover art the cover project`
      : `${title} cover art the cover project`;
  }
  return `${title}${author ? ` ${author}` : ''} ${type} Cover Image`;
}

export function mediaCoverResultCount(type: GoogleCoverMediaType) {
  return type === 'movie' ? 5 : 3;
}

export async function getMediaCovers(
  title: string,
  author: string | undefined,
  type: GoogleCoverMediaType,
  movieFormat: MovieFormat | undefined,
  recordGoogleQuery: () => Promise<void>,
) {
  const imgArr: string[] = [];
  const apiKey = process.env.GOOGLE_SEARCH_API_KEY;
  const cx = process.env.GOOGLE_SEARCH_CX;
  if (!cx || !apiKey) {
    throw new Error('Google Custom Search API key or CX not set');
  }
  const resultCount = mediaCoverResultCount(type);
  const query = mediaCoverSearchQuery(title, author, type, movieFormat);
  const params = new URLSearchParams({
    q: query,
    cx,
    key: apiKey,
    searchType: 'image',
    num: String(resultCount),
  });
  const { data } = await axios
    .get<{
      items?: { link: string }[];
    }>(`https://www.googleapis.com/customsearch/v1?${params.toString()}`)
    .finally(recordGoogleQuery);
  (data.items ?? []).forEach((i) => imgArr.push(i.link));
  const successfulImages = imgArr.length;
  const missing = resultCount - successfulImages;
  for (let i = 0; i < missing; i++) {
    imgArr.push('/images/placeholder-image.png');
  }
  return imgArr;
}
