'use client';

import { useFormContext, useWatch } from 'react-hook-form';
import { FormControl, FormField, FormItem } from '@/components/ui/form';
import type { CollectorFormData } from './collector-form/collector-form-schema';

export default function IncludeAlbumCodesOption() {
  const { control } = useFormContext<CollectorFormData>();
  const collectedData = useWatch<CollectorFormData, 'collectedData'>({
    control,
    name: 'collectedData',
  });
  const hasAlbums = (collectedData ?? []).some((block) => block.type === 'album');

  if (!hasAlbums) {
    return null;
  }

  return (
    <FormField
      control={control}
      name="includeAlbumCodesInPng"
      render={({ field }) => {
        const isChecked = field.value;
        return (
          <FormItem>
            <FormControl>
              <label
                className={`flex min-h-11 cursor-pointer items-center gap-2.5 rounded-[10px] border-[1.5px] px-3 py-2 has-focus-visible:outline-2 has-focus-visible:outline-offset-2 has-focus-visible:outline-[#2a4637] ${
                  isChecked
                    ? 'border-[#2a4637] bg-[#efebe5] text-[#2b2826]'
                    : 'border-[#ddd5cb] bg-white text-[#2b2826]'
                }`}
              >
                <input
                  type="checkbox"
                  className="sr-only"
                  name={field.name}
                  checked={isChecked}
                  onChange={(event) => field.onChange(event.target.checked)}
                  onBlur={field.onBlur}
                />
                <span
                  aria-hidden="true"
                  className={`flex h-[18px] w-[18px] shrink-0 items-center justify-center rounded-[4px] border-[1.5px] ${
                    isChecked
                      ? 'border-[#2a4637] bg-[#2a4637] text-white'
                      : 'border-[#b7aea4] bg-white'
                  }`}
                >
                  {isChecked ? (
                    <svg
                      width="12"
                      height="12"
                      viewBox="0 0 12 12"
                      fill="none"
                      aria-hidden="true"
                    >
                      <path
                        d="M2.5 6.2 L4.8 8.5 L9.5 3.5"
                        stroke="currentColor"
                        strokeWidth="1.8"
                        strokeLinecap="round"
                        strokeLinejoin="round"
                      />
                    </svg>
                  ) : null}
                </span>
                <span className="text-[13px] leading-tight font-extrabold">
                  Include Spotify codes in PNG
                </span>
              </label>
            </FormControl>
          </FormItem>
        );
      }}
    />
  );
}
