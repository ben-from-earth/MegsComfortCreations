import { useController, useFormContext } from 'react-hook-form';
import type { ListingFormValues } from '@/listings/listing-form-schema';
import { LISTING_STATUSES, LISTING_STATUS_LABELS } from 'lib/constants/listings';
import { EditorCard, FieldError } from './editor-card';
import RadioRow from './radio-row';

const STATUS_HELP = {
  active: 'Live in the shop',
  draft: 'Only admins can see it',
  hidden: 'Off the shop pages; the direct link still works',
} as const satisfies Record<(typeof LISTING_STATUSES)[number], string>;

const STATUS_ORDER = ['active', 'draft', 'hidden'] as const satisfies readonly (typeof LISTING_STATUSES)[number][];

export default function VisibilityCard() {
  const {
    control,
    formState: { errors },
  } = useFormContext<ListingFormValues>();
  const { field } = useController({ control, name: 'status' });

  return (
    <EditorCard title="Visibility">
      {(headingId) => (
        <>
          <div
            role="radiogroup"
            aria-labelledby={headingId}
            className="flex flex-col gap-2"
          >
            {STATUS_ORDER.map((status) => (
              <RadioRow
                key={status}
                label={LISTING_STATUS_LABELS[status]}
                help={STATUS_HELP[status]}
                checked={field.value === status}
                onSelect={() => field.onChange(status)}
              />
            ))}
          </div>
          <FieldError message={errors.images?.message} />
          <p className="m-0 text-xs font-semibold text-[#6b645d]">
            “Sold out” shows automatically when tracked stock reaches 0.
          </p>
        </>
      )}
    </EditorCard>
  );
}
