import { useFormContext, useWatch } from 'react-hook-form';
import {
  DEFAULT_PERSONALIZATION_CHAR_LIMIT,
  type ListingFormValues,
} from '@/listings/listing-form-schema';
import { FieldError, fieldLabelClassName, inputClassName } from './editor-card';

export default function PersonalizationCard() {
  const {
    control,
    getValues,
    register,
    setValue,
    formState: { errors },
  } = useFormContext<ListingFormValues>();
  const personalization = useWatch({ control, name: 'personalization' });

  const toggleEnabled = () => {
    const nextEnabled = !getValues('personalization.enabled');
    setValue('personalization.enabled', nextEnabled, { shouldDirty: true });
    if (nextEnabled && getValues('personalization.charLimit').trim() === '') {
      setValue('personalization.charLimit', DEFAULT_PERSONALIZATION_CHAR_LIMIT, {
        shouldDirty: true,
      });
    }
  };

  return (
    <section
      aria-labelledby="listing-personalization-heading"
      className="flex flex-col gap-3.5 rounded-2xl border border-[#e6e0d8] bg-white p-5"
    >
      <div className="flex items-center justify-between gap-3">
        <div>
          <h2
            id="listing-personalization-heading"
            className="m-0 text-base font-black"
          >
            Personalization
          </h2>
          <p className="mt-0.5 mb-0 text-[13px] font-semibold text-[#6b645d]">
            Ask the buyer for details, like the list of books for a custom
            ornament.
          </p>
        </div>
        <button
          type="button"
          role="switch"
          aria-checked={personalization.enabled}
          aria-labelledby="listing-personalization-heading"
          onClick={toggleEnabled}
          className={`relative h-[30px] w-[52px] shrink-0 cursor-pointer rounded-full border-0 p-0 ${
            personalization.enabled ? 'bg-[#3f5637]' : 'bg-[#cfc7bd]'
          }`}
        >
          <span
            className={`absolute top-[3px] h-6 w-6 rounded-full bg-white shadow-[0_1px_3px_rgba(0,0,0,0.3)] transition-[left] duration-150 ${
              personalization.enabled ? 'left-[25px]' : 'left-[3px]'
            }`}
          />
        </button>
      </div>

      {personalization.enabled ? (
        <div className="flex flex-wrap gap-4">
          <div className="flex flex-[1_1_320px] flex-col gap-3">
            <label className={fieldLabelClassName}>
              Instructions for the buyer
              <textarea
                rows={3}
                maxLength={500}
                {...register('personalization.instructions')}
                className="resize-y rounded-lg border border-[#e0d9d0] bg-[#fcfbf9] px-3 py-2.5 text-sm leading-normal text-[#2b2826] focus-visible:outline-3 focus-visible:outline-offset-2 focus-visible:outline-[#3d3935]"
              />
              <FieldError
                message={errors.personalization?.instructions?.message}
              />
            </label>
            <div className="flex flex-wrap items-end gap-3">
              <label className={fieldLabelClassName}>
                Character limit
                <input
                  type="text"
                  inputMode="numeric"
                  {...register('personalization.charLimit')}
                  className={`${inputClassName} h-[38px] w-[120px]`}
                />
              </label>
              <label className="flex h-[38px] items-center gap-2 text-sm font-bold text-[#2b2826]">
                <input
                  type="checkbox"
                  {...register('personalization.required')}
                  className="h-[18px] w-[18px] accent-[#3d3935]"
                />
                Required to order
              </label>
            </div>
            <FieldError message={errors.personalization?.charLimit?.message} />
          </div>

          <div className="flex flex-[1_1_260px] flex-col gap-1.5 rounded-xl bg-[#f7f4f0] p-3.5">
            <span className="text-[11px] font-extrabold tracking-[0.5px] text-[#6b645d] uppercase">
              What the buyer sees
            </span>
            <span className="text-sm font-extrabold">Add your personalization</span>
            <span className="text-[13px] whitespace-pre-line text-[#4a443f]">
              {personalization.instructions}
            </span>
            <span className="h-16 rounded-lg border border-[#ddd5cb] bg-white" />
            <span className="self-end text-[11px] font-bold text-[#6b645d]">
              0 / {personalization.charLimit}
            </span>
          </div>
        </div>
      ) : null}
    </section>
  );
}
