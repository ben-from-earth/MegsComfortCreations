'use client';

import ListingEditor from '@/listings/listing-editor/listing-editor';
import {
  DEFAULT_PERSONALIZATION_CHAR_LIMIT,
  type ListingFormValues,
} from '@/listings/listing-form-schema';

const NEW_LISTING_VALUES = {
  title: '',
  slug: '',
  division: 'custom-ornaments',
  description: '',
  tagsText: '',
  status: 'draft',
  basePrice: '',
  inventoryMode: 'made_to_order',
  stockQuantity: '',
  processingTime: '',
  shippingSize: 'small_package',
  images: [],
  optionGroups: [],
  personalization: {
    enabled: false,
    instructions: '',
    charLimit: DEFAULT_PERSONALIZATION_CHAR_LIMIT,
    required: true,
  },
} satisfies ListingFormValues;

export default function NewListingPage() {
  return <ListingEditor listingId={null} initialValues={NEW_LISTING_VALUES} />;
}
