import { useController, useFormContext } from 'react-hook-form';
import type { ListingFormValues } from '@/listings/listing-form-schema';
import {
  LISTING_INVENTORY_MODES,
  LISTING_INVENTORY_MODE_LABELS,
} from 'lib/constants/listings';
import {
  EditorCard,
  FieldError,
  fieldLabelClassName,
  inputClassName,
} from './editor-card';

export default function PriceInventoryCard() {
  const {
    control,
    register,
    formState: { errors },
  } = useFormContext<ListingFormValues>();
  const { field: inventoryField } = useController({
    control,
    name: 'inventoryMode',
  });

  return (
    <EditorCard title="Price & inventory">
      {() => (
        <>
          <label className={fieldLabelClassName}>
            Base price
            <span className="relative flex">
              <span
                aria-hidden="true"
                className="absolute top-[11px] left-3 text-[15px] font-extrabold text-[#6b645d]"
              >
                $
              </span>
              <input
                type="text"
                inputMode="decimal"
                {...register('basePrice')}
                className={`${inputClassName} h-[42px] w-full pl-[26px] text-[15px] font-extrabold`}
              />
            </span>
            <FieldError message={errors.basePrice?.message} />
          </label>

          <div className="flex flex-col gap-1.5">
            <span id="listing-inventory-label" className="text-xs font-bold text-[#6b645d]">
              Inventory
            </span>
            <div
              role="radiogroup"
              aria-labelledby="listing-inventory-label"
              className="flex gap-1 rounded-xl bg-[#f3f6f0] p-1"
            >
              {LISTING_INVENTORY_MODES.map((mode) => {
                const checked = inventoryField.value === mode;
                return (
                  <button
                    key={mode}
                    type="button"
                    role="radio"
                    aria-checked={checked}
                    onClick={() => inventoryField.onChange(mode)}
                    className={`h-9 flex-1 cursor-pointer rounded-[9px] border-0 text-[13px] font-extrabold ${
                      checked
                        ? 'bg-white text-[#2b2826] shadow-[0_1px_3px_rgba(40,35,30,0.15)]'
                        : 'bg-transparent text-[#6b645d]'
                    }`}
                  >
                    {LISTING_INVENTORY_MODE_LABELS[mode]}
                  </button>
                );
              })}
            </div>
            {inventoryField.value === 'tracked' ? (
              <label className={`${fieldLabelClassName} mt-1.5`}>
                In stock
                <input
                  type="text"
                  inputMode="numeric"
                  {...register('stockQuantity')}
                  className={inputClassName}
                />
                <FieldError message={errors.stockQuantity?.message} />
              </label>
            ) : null}
          </div>

          <label className={fieldLabelClassName}>
            <span>
              Processing time{' '}
              <span className="font-semibold">
                Shown on the listing, e.g. “Ships in 1–2 weeks”.
              </span>
            </span>
            <input
              type="text"
              maxLength={80}
              {...register('processingTime')}
              className={inputClassName}
            />
          </label>
        </>
      )}
    </EditorCard>
  );
}
