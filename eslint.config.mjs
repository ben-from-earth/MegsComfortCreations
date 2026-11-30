import { dirname } from 'path';
import { fileURLToPath } from 'url';
import { FlatCompat } from '@eslint/eslintrc';

const __filename = fileURLToPath(import.meta.url);
const __dirname = dirname(__filename);

const compat = new FlatCompat({
  baseDirectory: __dirname,
});

const eslintConfig = [
  // Bring in Next's recommended configs via compat
  ...compat.extends('next/core-web-vitals', 'next/typescript'),

  // Global ignores (flat config style)
  {
    ignores: [
      'node_modules/**',
      '.next/**',
      'out/**',
      'build/**',
      'next-env.d.ts',
    ],
  },

  {
    rules: {
      eqeqeq: ['error', 'always'],
    },
  },

  {
    files: [
      'app/mediacollector/cbb-images.tsx',
      'app/listings/listings-table.tsx',
      'app/listings/listing-editor/photos-card.tsx',
      'app/listings/listing-editor/delete-listing-dialog.tsx',
    ],
    rules: {
      '@next/next/no-img-element': 'off',
    },
  },
];

export default eslintConfig;
