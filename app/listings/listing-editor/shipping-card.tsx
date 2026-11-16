import { useController, useFormContext } from 'react-hook-form';
import type { ListingFormValues } from '@/listings/listing-form-schema';
import {
  LISTING_SHIPPING_SIZES,
  LISTING_SHIPPING_SIZE_HELP,
  LISTING_SHIPPING_SIZE_LABELS,
} from 'lib/constants/listings';
import { EditorCard } from './editor-card';
import RadioRow from './radio-row';

export default function ShippingCard() {
  const { control } = useFormContext<ListingFormValues>();
  const { field } = useController({ control, name: 'shippingSize' });

  return (
    <EditorCard title="Shipping">
      {(headingId) => (
        <div
          role="radiogroup"
          aria-labelledby={headingId}
          className="flex flex-col gap-2"
        >
          {LISTING_SHIPPING_SIZES.map((size) => (
            <RadioRow
              key={size}
              label={LISTING_SHIPPING_SIZE_LABELS[size]}
              help={LISTING_SHIPPING_SIZE_HELP[size]}
              checked={field.value === size}
              onSelect={() => field.onChange(size)}
            />
          ))}
        </div>
      )}
    </EditorCard>
  );
}
