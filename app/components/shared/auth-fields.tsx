'use client';

import { useField, useFormikContext } from 'formik';
import { useState, type InputHTMLAttributes, type ReactNode } from 'react';

export const AUTH_TITLE_CLASS =
  'm-0 font-(family-name:--font-dm-serif-display) text-[40px] leading-[1.05] font-normal';

export const AUTH_INTRO_CLASS = 'm-0 text-base leading-normal text-[#5b5047]';

export const PRIMARY_BUTTON_CLASS =
  'inline-flex h-11 cursor-pointer items-center justify-center gap-2 rounded-[10px] border-0 bg-[#2a4637] px-5 text-base font-extrabold text-white no-underline disabled:cursor-not-allowed disabled:bg-[#e3ddd5] disabled:text-[#5f5851]';

export const OUTLINED_BUTTON_CLASS =
  'inline-flex h-11 cursor-pointer items-center justify-center gap-2 rounded-[10px] border border-[#ddd5cb] bg-white px-5 text-base font-extrabold text-[#2b2826] no-underline hover:bg-[#f7f4f0] disabled:cursor-not-allowed disabled:opacity-60';

export const TEXT_BUTTON_CLASS =
  'cursor-pointer border-0 bg-transparent p-0 text-sm font-extrabold text-[#24493b] underline-offset-2 hover:underline';

const INPUT_BASE_CLASS =
  'h-12 w-full rounded-[10px] border bg-white px-3.5 text-base text-[#1f1b18] outline-none read-only:bg-[#fbf6ec] read-only:text-[#5b5047]';
const INPUT_VALID_CLASS =
  'border-[#cfc3b1] focus-visible:border-[#24493b] focus-visible:shadow-[0_0_0_1px_#24493b]';
const INPUT_INVALID_CLASS = 'border-[#b0533a] shadow-[0_0_0_1px_#b0533a]';

function useSubmittedError(name: string) {
  const [, meta] = useField(name);
  const { submitCount } = useFormikContext();
  return submitCount > 0 && meta.error ? meta.error : null;
}

type AuthFieldProps = {
  name: string;
  label: ReactNode;
  labelAside?: ReactNode;
  hint?: ReactNode;
  describedBy?: string;
} & Omit<InputHTMLAttributes<HTMLInputElement>, 'name' | 'id' | 'type'>;

type FieldShellProps = {
  name: string;
  label: ReactNode;
  labelAside?: ReactNode;
  hint?: ReactNode;
  error: string | null;
  children: ReactNode;
};

function FieldShell({
  name,
  label,
  labelAside,
  hint,
  error,
  children,
}: FieldShellProps) {
  return (
    <div className="flex min-w-0 flex-col gap-1.5">
      <div className="flex items-baseline justify-between gap-3">
        <label htmlFor={name} className="text-sm font-extrabold">
          {label}
        </label>
        {labelAside}
      </div>
      {children}
      {hint ? (
        <p
          id={`${name}-hint`}
          className="m-0 text-[13px] leading-[1.45] font-semibold text-[#6b645d]"
        >
          {hint}
        </p>
      ) : null}
      {error ? (
        <p
          id={`${name}-error`}
          className="m-0 text-[13px] font-bold text-[#9a3b26]"
        >
          {error}
        </p>
      ) : null}
    </div>
  );
}

function describedByIds(
  name: string,
  hint: ReactNode,
  error: string | null,
  extra: string | undefined,
) {
  const ids = [
    hint ? `${name}-hint` : null,
    error ? `${name}-error` : null,
    extra ?? null,
  ].filter((id) => id !== null);
  return ids.length > 0 ? ids.join(' ') : undefined;
}

export function AuthTextField({
  name,
  label,
  labelAside,
  hint,
  describedBy,
  type = 'text',
  className,
  ...inputProps
}: AuthFieldProps & { type?: 'text' | 'email' | 'tel' }) {
  const [field] = useField<string>(name);
  const error = useSubmittedError(name);

  return (
    <FieldShell
      name={name}
      label={label}
      labelAside={labelAside}
      hint={hint}
      error={error}
    >
      <input
        {...inputProps}
        {...field}
        id={name}
        type={type}
        aria-invalid={error ? true : undefined}
        aria-describedby={describedByIds(name, hint, error, describedBy)}
        className={`${INPUT_BASE_CLASS} ${error ? INPUT_INVALID_CLASS : INPUT_VALID_CLASS} ${className ?? ''}`}
      />
    </FieldShell>
  );
}

export function AuthPasswordField({
  name,
  label,
  labelAside,
  hint,
  describedBy,
  className,
  ...inputProps
}: AuthFieldProps) {
  const [field] = useField<string>(name);
  const error = useSubmittedError(name);
  const [isVisible, setIsVisible] = useState(false);

  return (
    <FieldShell
      name={name}
      label={label}
      labelAside={labelAside}
      hint={hint}
      error={error}
    >
      <div className="relative">
        <input
          {...inputProps}
          {...field}
          id={name}
          type={isVisible ? 'text' : 'password'}
          aria-invalid={error ? true : undefined}
          aria-describedby={describedByIds(name, hint, error, describedBy)}
          className={`${INPUT_BASE_CLASS} pr-[72px] ${error ? INPUT_INVALID_CLASS : INPUT_VALID_CLASS} ${className ?? ''}`}
        />
        <button
          type="button"
          aria-pressed={isVisible}
          onClick={() => setIsVisible((visible) => !visible)}
          className="absolute top-1/2 right-2 h-9 -translate-y-1/2 cursor-pointer rounded-lg border-0 bg-transparent px-2.5 text-sm font-black text-[#24493b] hover:bg-[#24493b]/5"
        >
          {isVisible ? 'Hide' : 'Show'}
        </button>
      </div>
    </FieldShell>
  );
}

export function AuthCheckbox({
  name,
  children,
}: {
  name: string;
  children: ReactNode;
}) {
  const [field] = useField({ name, type: 'checkbox' });

  return (
    <label className="flex cursor-pointer items-start gap-2.5 text-[15px] font-bold">
      <input
        {...field}
        type="checkbox"
        className="mt-0.5 size-[18px] flex-none cursor-pointer accent-[#24493b]"
      />
      <span>{children}</span>
    </label>
  );
}
