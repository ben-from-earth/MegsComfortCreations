import { useId, useRef, useState, type ChangeEvent, type DragEvent } from 'react';
import { useFormContext, useFormState, useWatch } from 'react-hook-form';
import type { ListingFormValues } from '@/listings/listing-form-schema';
import {
  LISTING_IMAGE_MIME_TYPES,
  MAX_LISTING_IMAGE_BYTES,
  MAX_LISTING_IMAGE_MB,
  MAX_LISTING_IMAGES,
  type ListingImageMimeType,
} from 'lib/constants/listings';
import { readFileAsBase64 } from 'lib/helpers/read-file-as-base64';
import { trpc } from 'lib/trpc/client';
import { FieldError, fieldLabelClassName, inputClassName } from './editor-card';

const TOO_LARGE_MESSAGE = `Too large · max ${MAX_LISTING_IMAGE_MB} MB`;
const WRONG_TYPE_MESSAGE = 'Use a JPG, PNG or WebP';
const UPLOAD_FAILED_MESSAGE = 'Upload failed · try again';

type PendingPhoto = { key: string; error: string | null };

function isPhotoMimeType(mimeType: string): mimeType is ListingImageMimeType {
  return LISTING_IMAGE_MIME_TYPES.some((allowed) => allowed === mimeType);
}

const tileButtonClassName =
  'flex h-7 w-7 cursor-pointer items-center justify-center rounded-full border-0 bg-white p-0 shadow-[0_1px_3px_rgba(0,0,0,0.3)] disabled:cursor-default disabled:opacity-45';

export default function PhotosCard({ listingKey }: { listingKey: string }) {
  const headingId = useId();
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const uploadQueueRef = useRef<Promise<void>>(Promise.resolve());
  const [pendingPhotos, setPendingPhotos] = useState<PendingPhoto[]>([]);
  const [altTextIndex, setAltTextIndex] = useState<number | null>(null);
  const [isDragOver, setIsDragOver] = useState(false);
  const { control, getValues, register, setValue } =
    useFormContext<ListingFormValues>();
  const images = useWatch({ control, name: 'images' });
  const { errors, isSubmitted } = useFormState({ control, name: 'images' });
  const { mutateAsync: uploadImage } = trpc.listings.uploadImage.useMutation();

  const uploadingCount = pendingPhotos.filter(
    (photo) => photo.error === null,
  ).length;
  const isFull = images.length + uploadingCount >= MAX_LISTING_IMAGES;

  const setImages = (nextImages: ListingFormValues['images']) => {
    setAltTextIndex(null);
    setValue('images', nextImages, {
      shouldDirty: true,
      shouldValidate: isSubmitted,
    });
  };

  const movePhoto = (fromIndex: number, toIndex: number) => {
    const nextImages = [...getValues('images')];
    const [moved] = nextImages.splice(fromIndex, 1);
    nextImages.splice(toIndex, 0, moved);
    setImages(nextImages);
  };

  const uploadPhoto = async (
    key: string,
    file: File,
    mimeType: ListingImageMimeType,
  ) => {
    try {
      const dataBase64 = await readFileAsBase64(file);
      const uploaded = await uploadImage({
        listingKey,
        sortOrder: getValues('images').length,
        fileName: file.name,
        mimeType,
        dataBase64,
      });
      setImages([
        ...getValues('images'),
        {
          url: uploaded.url,
          altText: '',
          mimeType: uploaded.mimeType,
          sizeBytes: uploaded.sizeBytes,
        },
      ]);
      setPendingPhotos((current) =>
        current.filter((photo) => photo.key !== key),
      );
    } catch {
      setPendingPhotos((current) =>
        current.map((photo) =>
          photo.key === key ? { ...photo, error: UPLOAD_FAILED_MESSAGE } : photo,
        ),
      );
    }
  };

  const addFiles = (files: File[]) => {
    const room = MAX_LISTING_IMAGES - images.length - uploadingCount;
    const addedPhotos: PendingPhoto[] = [];
    for (const file of files.slice(0, Math.max(room, 0))) {
      const key = crypto.randomUUID();
      const mimeType = file.type;
      if (!isPhotoMimeType(mimeType)) {
        addedPhotos.push({ key, error: WRONG_TYPE_MESSAGE });
        continue;
      }
      if (file.size > MAX_LISTING_IMAGE_BYTES) {
        addedPhotos.push({ key, error: TOO_LARGE_MESSAGE });
        continue;
      }
      addedPhotos.push({ key, error: null });
      uploadQueueRef.current = uploadQueueRef.current.then(() =>
        uploadPhoto(key, file, mimeType),
      );
    }
    setPendingPhotos((current) => [...current, ...addedPhotos]);
  };

  const handleFileInput = (event: ChangeEvent<HTMLInputElement>) => {
    addFiles([...(event.target.files ?? [])]);
    event.target.value = '';
  };

  const handleDrop = (event: DragEvent<HTMLButtonElement>) => {
    event.preventDefault();
    setIsDragOver(false);
    if (!isFull) {
      addFiles([...event.dataTransfer.files]);
    }
  };

  return (
    <section
      aria-labelledby={headingId}
      className="flex flex-col gap-3 rounded-2xl border border-[#e6e0d8] bg-white p-5"
    >
      <div className="flex flex-wrap items-baseline justify-between gap-2.5">
        <h2 id={headingId} className="m-0 text-base font-black">
          Photos{' '}
          <span className="text-[13px] font-bold text-[#6b645d]">
            {images.length} of {MAX_LISTING_IMAGES}
          </span>
        </h2>
        <span className="text-xs font-bold text-[#6b645d]">
          The first photo is the cover in the shop. Use the arrows to reorder.
        </span>
      </div>

      <input
        ref={fileInputRef}
        type="file"
        accept={LISTING_IMAGE_MIME_TYPES.join(',')}
        multiple
        className="hidden"
        onChange={handleFileInput}
      />

      <div className="grid grid-cols-5 gap-3">
        {images.map((image, index) => {
          const photoNumber = index + 1;
          const isAltTextOpen = altTextIndex === index;
          return (
            <div key={`${image.url}-${index}`} className="relative">
              <button
                type="button"
                aria-expanded={isAltTextOpen}
                onClick={() => setAltTextIndex(isAltTextOpen ? null : index)}
                className={`block aspect-square w-full cursor-pointer overflow-hidden rounded-[10px] border-0 bg-[#eee8e0] p-0 ${
                  index === 0 ? 'shadow-[0_0_0_2px_#fff,0_0_0_4px_#3d3935]' : ''
                }`}
              >
                <img
                  src={image.url}
                  alt={image.altText || `Photo ${photoNumber}`}
                  className="h-full w-full object-cover"
                />
              </button>
              {index === 0 ? (
                <span className="pointer-events-none absolute top-2 left-2 inline-flex h-[22px] items-center rounded-full bg-white px-2 text-[11px] font-black shadow-[0_1px_3px_rgba(0,0,0,0.25)]">
                  Cover
                </span>
              ) : null}
              {image.altText ? (
                <span className="pointer-events-none absolute top-2 right-2 inline-flex h-[22px] items-center rounded-full bg-white px-2 text-[11px] font-black text-[#6b645d] shadow-[0_1px_3px_rgba(0,0,0,0.25)]">
                  Alt
                </span>
              ) : null}
              <div className="absolute right-1.5 bottom-1.5 left-1.5 flex justify-between">
                <span className="flex gap-1">
                  <button
                    type="button"
                    aria-label={`Move photo ${photoNumber} earlier`}
                    disabled={index === 0}
                    onClick={() => movePhoto(index, index - 1)}
                    className={`${tileButtonClassName} text-base font-black text-[#2b2826]`}
                  >
                    ‹
                  </button>
                  <button
                    type="button"
                    aria-label={`Move photo ${photoNumber} later`}
                    disabled={index === images.length - 1}
                    onClick={() => movePhoto(index, index + 1)}
                    className={`${tileButtonClassName} text-base font-black text-[#2b2826]`}
                  >
                    ›
                  </button>
                </span>
                <button
                  type="button"
                  aria-label={`Delete photo ${photoNumber}`}
                  onClick={() =>
                    setImages(
                      getValues('images').filter(
                        (_, imageIndex) => imageIndex !== index,
                      ),
                    )
                  }
                  className={`${tileButtonClassName} text-[#9a3b26]`}
                >
                  <TrashIcon />
                </button>
              </div>
              {isAltTextOpen ? (
                <div
                  className={`absolute top-full z-30 mt-2 flex w-60 flex-col gap-2 rounded-xl border border-[#e6e0d8] bg-white p-3 shadow-[0_8px_24px_rgba(40,35,30,0.18)] ${
                    index % 5 >= 3 ? 'right-0' : 'left-0'
                  }`}
                >
                  <label className={fieldLabelClassName}>
                    Alt text
                    <input
                      type="text"
                      maxLength={200}
                      {...register(`images.${index}.altText`)}
                      onKeyDown={(event) => {
                        if (event.key === 'Enter' || event.key === 'Escape') {
                          event.preventDefault();
                          setAltTextIndex(null);
                        }
                      }}
                      className={inputClassName}
                    />
                  </label>
                  <button
                    type="button"
                    onClick={() => setAltTextIndex(null)}
                    className="inline-flex h-11 cursor-pointer items-center justify-center self-end rounded-[10px] border-0 bg-[#2a4637] px-5 text-base font-extrabold text-white"
                  >
                    Done
                  </button>
                </div>
              ) : null}
            </div>
          );
        })}

        {pendingPhotos.map((photo) => (
          <div
            key={photo.key}
            className="flex aspect-square flex-col items-center justify-center gap-2 rounded-[10px] border border-[#e0d9d0] bg-[#fcfbf9] p-2 text-center"
          >
            {photo.error === null ? (
              <>
                <span
                  aria-hidden="true"
                  className="h-6 w-6 animate-spin rounded-full border-[3px] border-[#e0d9d0] border-t-[#3d3935]"
                />
                <span className="text-[11px] font-extrabold text-[#6b645d]">
                  Uploading…
                </span>
              </>
            ) : (
              <>
                <span className="text-[11px] font-extrabold text-[#9a3b26]">
                  {photo.error}
                </span>
                <button
                  type="button"
                  onClick={() =>
                    setPendingPhotos((current) =>
                      current.filter((pending) => pending.key !== photo.key),
                    )
                  }
                  className="cursor-pointer border-0 bg-transparent p-0 text-[11px] font-extrabold text-[#4a443f] underline"
                >
                  Dismiss
                </button>
              </>
            )}
          </div>
        ))}

        <button
          type="button"
          disabled={isFull}
          onClick={() => fileInputRef.current?.click()}
          onDragOver={(event) => {
            if (isFull) {
              return;
            }
            event.preventDefault();
            setIsDragOver(true);
          }}
          onDragLeave={() => setIsDragOver(false)}
          onDrop={handleDrop}
          className={`flex aspect-square w-full cursor-pointer flex-col items-center justify-center gap-1 rounded-[10px] border-[1.5px] border-dashed p-0 text-[#6b645d] disabled:cursor-not-allowed disabled:opacity-60 ${
            isDragOver ? 'border-[#3d3935] bg-[#f3f6f0]' : 'border-[#b3aaa0] bg-[#fcfbf9]'
          }`}
        >
          {isFull ? (
            <span className="text-xs font-extrabold">
              {MAX_LISTING_IMAGES} of {MAX_LISTING_IMAGES}
            </span>
          ) : (
            <>
              <svg
                width="22"
                height="22"
                viewBox="0 0 24 24"
                fill="none"
                stroke="currentColor"
                strokeWidth="2.2"
                strokeLinecap="round"
                aria-hidden="true"
              >
                <path d="M12 5v14M5 12h14" />
              </svg>
              <span className="text-xs font-extrabold">Add photos</span>
              <span className="text-[11px] font-semibold">or drop them here</span>
            </>
          )}
        </button>
      </div>

      <FieldError message={errors.images?.message} />
    </section>
  );
}

function TrashIcon() {
  return (
    <svg
      width="13"
      height="13"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2.2"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      <path d="M4 7h16" />
      <path d="M9 7V4h6v3" />
      <path d="M6 7l1 13h10l1-13" />
    </svg>
  );
}
