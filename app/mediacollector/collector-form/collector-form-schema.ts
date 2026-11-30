import z from 'zod';
import { MOVIE_FORMATS } from 'lib/constants/movie-formats';
import { mediaItemFormSchema } from './media-item-form-schema';
export { mediaItemFormSchema } from './media-item-form-schema';
export type { MediaItemForm } from './media-item-form-schema';

export const BOOK_CLUB_REPEAT_MIN = 1;
export const BOOK_CLUB_REPEAT_MAX = 25;

export const PNG_FORMAT_VALUES = ['3', '5'] as const;
export type PngFormat = (typeof PNG_FORMAT_VALUES)[number];

export const PNG_FORMAT_OPTIONS = [
  { value: '3', label: '3 mm' },
  { value: '5', label: '5 mm' },
] satisfies ReadonlyArray<{ value: PngFormat; label: string }>;

export const collectorFormSchema = z.object({
  orderNumber: z.string().trim().min(1, 'Etsy order number is required.'),
  customerName: z.string().trim().min(1, 'Customer name is required.'),
  bookClubRepeat: z
    .number()
    .int()
    .min(BOOK_CLUB_REPEAT_MIN, 'Book Club Repeat Number must be at least 1.')
    .max(BOOK_CLUB_REPEAT_MAX),
  collectionList: z.object({
    book: z.array(
      z.object({ title: z.string(), author: z.string().optional() }),
    ),
    movie: z.array(
      z.object({ title: z.string(), author: z.string().optional() }),
    ),
    videoGame: z.array(
      z.object({ title: z.string(), author: z.string().optional() }),
    ),
    album: z.array(
      z.object({ title: z.string(), author: z.string().optional() }),
    ),
  }),
  movieFormat: z.enum(MOVIE_FORMATS),
  collectedData: z.array(mediaItemFormSchema),
  pngExportBlockIds: z.array(z.string()),
  includeAlbumCodesInPng: z.boolean(),
  pngFormat: z
    .enum(PNG_FORMAT_VALUES, {
      error: 'Please select a PNG template option',
    })
    .nullable()
    .refine((value) => value !== null, {
      message: 'Please select a PNG template option',
    }),
});

export type CollectorFormData = z.infer<typeof collectorFormSchema>;
