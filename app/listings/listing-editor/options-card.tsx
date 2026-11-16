import { useFieldArray, useFormContext, useWatch } from 'react-hook-form';
import type { ListingFormValues } from '@/listings/listing-form-schema';
import { MAX_OPTION_GROUPS, MAX_OPTION_VALUES } from 'lib/constants/listings';
import { FieldError } from './editor-card';

const optionInputClassName =
  'h-[38px] rounded-lg border border-[#e0d9d0] bg-white px-2.5 text-sm text-[#2b2826] focus-visible:outline-3 focus-visible:outline-offset-2 focus-visible:outline-[#3d3935]';

const choiceGridClassName = 'grid grid-cols-[minmax(0,1fr)_140px_40px] gap-2';

export default function OptionsCard() {
  const { control } = useFormContext<ListingFormValues>();
  const { fields, append, remove } = useFieldArray({
    control,
    name: 'optionGroups',
  });

  return (
    <section
      aria-labelledby="listing-options-heading"
      className="flex flex-col gap-3.5 rounded-2xl border border-[#e6e0d8] bg-white p-5"
    >
      <div className="flex flex-wrap items-baseline justify-between gap-2.5">
        <h2 id="listing-options-heading" className="m-0 text-base font-black">
          Options
        </h2>
        <span className="text-xs font-bold text-[#6b645d]">
          Choices the buyer makes. Each can change the price.
        </span>
      </div>

      {fields.map((field, groupIndex) => (
        <OptionGroup
          key={field.id}
          groupIndex={groupIndex}
          onRemove={() => remove(groupIndex)}
        />
      ))}

      <button
        type="button"
        disabled={fields.length >= MAX_OPTION_GROUPS}
        onClick={() =>
          append({ name: '', values: [{ name: '', priceDelta: '' }] })
        }
        className="inline-flex h-[38px] cursor-pointer items-center gap-1.5 self-start rounded-[10px] border border-[#ddd5cb] bg-white px-3.5 text-[13px] font-extrabold text-[#2b2826] disabled:cursor-not-allowed disabled:opacity-50"
      >
        <svg
          width="14"
          height="14"
          viewBox="0 0 24 24"
          fill="none"
          stroke="currentColor"
          strokeWidth="2.6"
          strokeLinecap="round"
          aria-hidden="true"
        >
          <path d="M12 5v14M5 12h14" />
        </svg>
        Add an option (e.g. Size, Color)
      </button>
    </section>
  );
}

function OptionGroup({
  groupIndex,
  onRemove,
}: {
  groupIndex: number;
  onRemove: () => void;
}) {
  const {
    control,
    register,
    formState: { errors },
  } = useFormContext<ListingFormValues>();
  const { fields, append, remove } = useFieldArray({
    control,
    name: `optionGroups.${groupIndex}.values`,
  });
  const group = useWatch({ control, name: `optionGroups.${groupIndex}` });
  const groupErrors = errors.optionGroups?.[groupIndex];

  return (
    <div className="flex flex-col gap-2.5 rounded-xl bg-[#f7f4f0] p-3.5">
      <div className="flex items-start gap-2.5">
        <label className="flex flex-1 flex-col gap-1 text-xs font-bold text-[#6b645d]">
          Option name
          <input
            type="text"
            {...register(`optionGroups.${groupIndex}.name`)}
            className={`${optionInputClassName} font-bold`}
          />
          <FieldError message={groupErrors?.name?.message} />
        </label>
        <button
          type="button"
          aria-label={`Remove option ${group.name}`}
          onClick={onRemove}
          className="mt-[18px] h-[38px] cursor-pointer rounded-lg border-0 bg-transparent px-3 text-[13px] font-bold text-[#6b645d]"
        >
          Remove
        </button>
      </div>

      <div
        className={`${choiceGridClassName} items-center text-[11px] font-extrabold tracking-[0.5px] text-[#6b645d] uppercase`}
      >
        <span>Choice</span>
        <span>Price change</span>
        <span />
      </div>

      {fields.map((field, valueIndex) => {
        const choiceName = group.values[valueIndex]?.name ?? '';
        const valueErrors = groupErrors?.values?.[valueIndex];
        return (
          <div key={field.id} className={`${choiceGridClassName} items-start`}>
            <span className="flex flex-col gap-1">
              <input
                type="text"
                aria-label="Choice"
                {...register(`optionGroups.${groupIndex}.values.${valueIndex}.name`)}
                className={optionInputClassName}
              />
              <FieldError message={valueErrors?.name?.message} />
            </span>
            <span className="flex flex-col gap-1">
              <span className="relative flex">
                <span
                  aria-hidden="true"
                  className="absolute top-2.5 left-2.5 text-sm font-bold text-[#6b645d]"
                >
                  +$
                </span>
                <input
                  type="text"
                  inputMode="decimal"
                  placeholder="0.00"
                  aria-label={`Price change for ${choiceName}`}
                  {...register(
                    `optionGroups.${groupIndex}.values.${valueIndex}.priceDelta`,
                  )}
                  className={`${optionInputClassName} w-full pl-[30px]`}
                />
              </span>
              <FieldError message={valueErrors?.priceDelta?.message} />
            </span>
            <button
              type="button"
              aria-label={`Remove ${choiceName}`}
              disabled={fields.length === 1}
              onClick={() => remove(valueIndex)}
              className="h-9 w-9 cursor-pointer rounded-lg border-0 bg-transparent p-0 text-lg text-[#6b645d] disabled:cursor-not-allowed disabled:opacity-40"
            >
              ×
            </button>
          </div>
        );
      })}

      <button
        type="button"
        disabled={fields.length >= MAX_OPTION_VALUES}
        onClick={() => append({ name: '', priceDelta: '' })}
        className="h-8 cursor-pointer self-start rounded-full border border-dashed border-[#8a837c] bg-white px-3 text-xs font-extrabold text-[#4a443f] disabled:cursor-not-allowed disabled:opacity-50"
      >
        + Add choice
      </button>
    </div>
  );
}
