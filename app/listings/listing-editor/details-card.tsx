import { useState, type ReactNode } from 'react';
import { useController, useFormContext, useWatch } from 'react-hook-form';
import type { ListingFormValues } from '@/listings/listing-form-schema';
import { SHOP_DIVISIONS } from '@/shop/shop-divisions';
import {
  EditorCard,
  FieldError,
  fieldLabelClassName,
  inputClassName,
} from './editor-card';

export default function DetailsCard({ urlField }: { urlField: ReactNode }) {
  const {
    control,
    register,
    formState: { errors },
  } = useFormContext<ListingFormValues>();
  const { field: divisionField } = useController({ control, name: 'division' });

  return (
    <EditorCard title="Details">
      {() => (
        <>
          <label className={fieldLabelClassName}>
            Title
            <input
              type="text"
              {...register('title')}
              className={`${inputClassName} h-[42px] text-[15px] font-bold`}
            />
            <FieldError message={errors.title?.message} />
          </label>

          {urlField}

          <div className="flex flex-col gap-1.5">
            <span id="listing-category-label" className="text-xs font-bold text-[#6b645d]">
              Shop category
            </span>
            <div
              role="radiogroup"
              aria-labelledby="listing-category-label"
              className="flex flex-wrap gap-2"
            >
              {SHOP_DIVISIONS.map((division) => {
                const checked = divisionField.value === division.slug;
                return (
                  <button
                    key={division.slug}
                    type="button"
                    role="radio"
                    aria-checked={checked}
                    onClick={() => divisionField.onChange(division.slug)}
                    className={`h-9 cursor-pointer rounded-full px-3.5 text-[13px] font-extrabold ${
                      checked
                        ? 'border border-[#3d3935] bg-[#3d3935] text-white'
                        : 'border border-[#ddd5cb] bg-white text-[#4a443f]'
                    }`}
                  >
                    {division.label}
                  </button>
                );
              })}
            </div>
          </div>

          <label className={fieldLabelClassName}>
            Description
            <textarea
              rows={5}
              maxLength={5000}
              {...register('description')}
              className="resize-y rounded-lg border border-[#e0d9d0] bg-[#fcfbf9] px-3 py-2.5 text-sm leading-normal text-[#2b2826] focus-visible:outline-3 focus-visible:outline-offset-2 focus-visible:outline-[#3d3935]"
            />
            <FieldError message={errors.description?.message} />
          </label>

          <label className={fieldLabelClassName}>
            <span>
              Search tags{' '}
              <span className="font-semibold">
                Separate with commas. Helps people find it in the shop search.
              </span>
            </span>
            <input type="text" {...register('tagsText')} className={inputClassName} />
          </label>
        </>
      )}
    </EditorCard>
  );
}

export function NewListingUrl() {
  return (
    <div className="flex flex-col gap-1.5">
      <span className="text-xs font-bold text-[#6b645d]">URL</span>
      <span className="text-sm font-semibold text-[#6b645d]">
        Set from the title when you save
      </span>
    </div>
  );
}

export function SavedListingUrl() {
  const {
    control,
    register,
    formState: { errors },
  } = useFormContext<ListingFormValues>();
  const [division, slug] = useWatch({ control, name: ['division', 'slug'] });
  const [isEditing, setIsEditing] = useState(false);

  if (isEditing || errors.slug) {
    return (
      <label className={fieldLabelClassName}>
        URL
        <span className="flex items-center gap-1 text-sm font-semibold text-[#6b645d]">
          /shop/{division}/
          <input
            type="text"
            {...register('slug')}
            className={`${inputClassName} min-w-0 flex-1`}
          />
        </span>
        <FieldError message={errors.slug?.message} />
      </label>
    );
  }

  return (
    <div className="flex flex-col gap-1.5">
      <span className="text-xs font-bold text-[#6b645d]">URL</span>
      <span className="flex flex-wrap items-center gap-2 text-sm font-semibold text-[#4a443f]">
        /shop/{division}/{slug}
        <button
          type="button"
          onClick={() => setIsEditing(true)}
          className="cursor-pointer border-0 bg-transparent p-0 text-sm font-extrabold text-[#3d3935] underline"
        >
          Edit
        </button>
      </span>
    </div>
  );
}
